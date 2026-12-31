# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1
<#
.SYNOPSIS
    On a test guest: the released OutlookAI, installed as a person installs it, updates itself to a release
    candidate; then the new version's Settings button and one request from its AI pane. One phase per call.

.DESCRIPTION
    RUN BY Testbed/host/Invoke-ReleaseRehearsal.ps1 and by nothing else: it takes the guest, stages what the
    phases need, calls a case's phases in order, fetches the results and puts the guest back. The clean-machine item of
    2026-12-26: three things nobody had seen work. Docs/live-tier-on-the-vm.md section 4.19 is the record.

    THE LOOPBACK STAND-IN FOR GITHUB. The released version is not changed in any way, so it asks
    https://api.github.com itself. This guest has no network; its hosts file names the four hosts below as
    127.0.0.1, a server of this script answers there, and a certificate made here, which only this guest
    trusts, names them:
      api.github.com                          the latest release: GitHub's own answer for the released
                                              version, with the candidate's tag, name, size and notes in it;
                                              304 when asked with the ETag it gave, as GitHub does
      github.com                              the installer's address: 302, as GitHub answers
      release-assets.githubusercontent.com    the installer
      builds.dotnet.microsoft.com             Microsoft's .NET runtime package, which setup downloads: served,
                                              refused, or stopped half-way (runtime in rehearsal.json)

    THE PHASES, each its own process, in this order:
      Prepare      elevated, session 0. Takes out the add-in the guest's checkpoint holds, and every trace of
                   it for this user, so that OutlookAI was never here; certificate, hosts file, the server.
      Serve        the server, as SYSTEM, until the guest is restored.
      Install      the released installer, double-clicked: no arguments.
      FirstStart   Outlook started as Explorer starts it; the "Publisher cannot be verified" question
                   answered with Install, as a person does; the update polled, downloaded and checked; the
                   pane's own words about it.
      Update       Outlook's window closed with its X; the update installs itself. With -WithServer an agent's
                   mail server of the released version is connected to Outlook meanwhile.
      UpdateStalls the same, but Microsoft's runtime stops half-way and its connection stays open: Outlook is
                   opened meanwhile, and setup has to end within its own limit.
      SecondStart  the new version: nothing asked, the group on the Home tab, its Settings button, the poll
                   that finds nothing newer, what the update kept, a switch for each AI app, the mail server.
      Pane         a new mail, one instruction, the answer of a stand-in for Claude Code in the draft; how the
                   pane's parts stand in it, also dragged wider and narrower, and with a button of the person's own.
      QuickPane    a request at once after Outlook's start, with the real Claude Code, not logged in.
      Scaled       the pane at 125, 150 and 200 %, where the guest's screen offers that, with an error in
                   it that has to be on screen to its last words, and in a window so low that the pane scrolls.
      Uninstall    the uninstaller: every setting and the person's own files stay, everything else goes.
      InstallAgain the candidate again: the choices from before the uninstall are in use.
      InstallCandidate  the candidate alone, on a PC that never had OutlookAI, for the case PaneOnly.
      NoCertificate    the candidate on such a PC, and its certificate taken out of TrustedPublisher before Outlook
                   first starts, as on a PC where setup could not install it: what Outlook does with the add-in then.
      BrokenUninstall  an uninstall ended half-way; the next setup puts everything back.
      FreshInstall the candidate on a PC that never had OutlookAI and has no AI app, and its uninstall.
      HeldUpdate   after FirstStart, a program has a file of OutlookAI's open when the update starts: the update
                   gives way without a question, and the next start of Outlook fetches it again. That one meets a
                   mail server that runs as administrator, and says so. Then the candidate by hand, with Outlook
                   open and such a file in use: it names its folder. Each time Cancel leaves everything as it was.
      AbortedSetup the candidate over itself, cancelled while it writes its files: the version that was there stays
                   whole. Then the same ended by force: what Outlook shows then, and the setup that a person runs
                   again makes OutlookAI whole. Until then Outlook starts without it and asks nothing.
      LeftAlone    the candidate over itself as the updater runs it, twice, with a mail server that runs as
                   administrator in the way, and nobody at the PC: the message ends by itself, and mail works again.
                   While it stands, another update by itself ends quietly, and a setup by hand says why it waits.
      EmptyMoment  the candidate over itself, and Outlook opened in the moment OutlookAI's folder is empty: it starts
                   without OutlookAI and asks nothing, and the next one has it. Also how long Outlook takes from the
                   moment it loads an add-in until OutlookAI has started, for which setup leaves it three seconds.
      OpenUninstall  the uninstaller while Outlook is open: OutlookAI goes, and that Outlook keeps it until it closes.
                   Then beside a mail server that runs as administrator: what that one runs goes at the next sign-in.
      RuntimeLater Outlook, Settings and the mail server without the runtime; then it can be had, and the next
                   start of Outlook has to bring it.
      PracticeGround, ChatUpdate and the rest of the practice cases' phases are RehearsalPractice.ps1's, which says
      what each does.

    THE STAND-IN FOR CLAUDE CODE is the live pane tests' own (T2 ClaudeCliStandIn): the host takes its source
    out of that class, and the guest compiles it to where the pane starts Claude Code. No login, no model.

    THE AI APPS, when the host has them: Claude Code and Codex themselves, never logged in, with another
    program's mail-unrelated server and a rule of the person's in each. Either Claude Code has the entry the
    released version writes, or the person told that version to stay out of it (claudeCode in rehearsal.json).
    Update says what their settings hold afterwards, SecondStart uses Claude Code's switch in OutlookAI
    Settings. For the Pane phase alone the stand-in takes claude.exe's place.

    MAIL. A phase opens one compose window as a person does, never sends, never saves and closes it without
    saving; the pane writes into that window, which is what is measured. No item is made, changed, moved or
    deleted by this script, and the checkpoint takes back whatever Outlook did.

    WHAT EACH PHASE WRITES into <Dir>\results: <phase>.json - every check with its verdict and what was seen -
    and numbered pictures of the screen. The exit code is 0 when every check held, else 1.

    THE GUARD: vmadmin (Assert-TestbedGuest) on an Outlook guest, and -Execute. Windows PowerShell 5.1 only:
    no ternary, no `??`, ASCII only.

.PARAMETER Phase
    The phase to run.

.PARAMETER Dir
    The folder the host staged everything in, rehearsal.json among it.

.PARAMETER SelfTest
    The pure decisions, against made-up inputs. Touches nothing; runs on the build VM.
#>
[CmdletBinding()]
param(
    [ValidateSet('', 'Prepare', 'Serve', 'Install', 'FirstStart', 'Update', 'SecondStart', 'Pane', 'QuickPane', 'Scaled', 'Uninstall', 'InstallAgain', 'BrokenUninstall', 'FreshInstall', 'UpdateStalls', 'RuntimeLater', 'InstallCandidate', 'NoCertificate', 'HeldUpdate', 'AbortedSetup', 'LeftAlone', 'EmptyMoment', 'OpenUninstall', 'PracticeGround', 'ChatUpdate', 'NextReady', 'KeptInstaller', 'Meanwhile', 'FullDiskUpdate', 'BusyOutlook', 'FullDisk', 'MachineRuntime', 'OtherUser', 'OtherUserRun')] [string] $Phase = '',
    [string]   $Dir = 'C:\OutlookAI-Q5\release-rehearsal',
    [switch]   $Execute,
    [string[]] $ExpectedUser = @('vmadmin'),
    [switch]   $SelfTest
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'ScriptHelpers.ps1')
. (Join-Path $PSScriptRoot 'RehearsalPractice.ps1')

$OutlookExe = 'C:\Program Files\Microsoft Office\root\Office16\OUTLOOK.EXE'
$SetupDir = Join-Path $env:LOCALAPPDATA 'OutlookAI\Setup'
$AppKey = 'HKCU:\Software\OutlookAI'
$AddInKey = 'HKCU:\Software\Microsoft\Office\Outlook\Addins\OutlookAI'
# Where an uninstall keeps the person's settings while it carries out its list (Installer.iss, SetSettingsAside).
$KeptKey = 'HKCU:\Software\OutlookAI.KeptByUninstall'
$InclusionKey = 'Software\Microsoft\VSTO\Security\Inclusion'
$UninstallKey = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\{78AF2871-0CEB-4451-B80D-455552E37C91}_is1'
# What Windows carries out at this user's next sign-in, and what the uninstaller puts there (Installer.iss).
$AtNextSignIn = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\RunOnce'
$AtNextSignInName = 'OutlookAI leftovers'
# The copy of itself that a refused update leaves beside its folder.
$SetupCopy = 'Setup.update.exe'
# A mail server as an AI app that runs as administrator starts one: an elevated task runs it until this file is gone.
$AdminServerTask = 'OutlookAI-MailServerAsAdministrator'
$AdminServerFlag = Join-Path $Dir 'state\admin-server'
$ServedHosts = @('api.github.com', 'github.com', 'release-assets.githubusercontent.com', 'builds.dotnet.microsoft.com')
$ServerTask = 'OutlookAI-LoopbackGitHub'
$TrustPromptTitle = 'Microsoft Office Customization Installer'
$Instruction = 'Write a short mail that the rehearsal went well.'
$AnswerLine = 'The rehearsal went well, says the stand-in for Claude.'
$ServerExe = Join-Path $SetupDir 'McpServer\OutlookAI.McpServer.exe'
$AppsDir = Join-Path $env:USERPROFILE '.local\bin'
$ClaudeExe = Join-Path $AppsDir 'claude.exe'
$CodexExe = Join-Path $AppsDir 'codex.exe'
# How the released version writes its own entry in Claude Code.
$ReleasedClaudeCommand = '${LOCALAPPDATA}/OutlookAI/Setup/McpServer/OutlookAI.McpServer.exe'
# What that version left beside Claude Code's configuration when it changed it: the file as it was before.
$ClaudeCopy = Join-Path $env:USERPROFILE '.claude.json.outlookai-backup'
$OtherServer = 'C:\Tools\other-server.exe'
$OtherRule = 'Bash(git status)'
# The person's choices: a prompt of the new version's, the switch for bigger data files, and a value no version knows.
$PromptText = 'You write plain mail for the release rehearsal. Answer with the mail alone.'
# What v3.1.0.325 noted about its registration in Claude Code, which an update takes away.
$OldNotes = '\\OutlookAI\\Mcp\\(Status|Detail|Command|ResolvedServerPath|Healed) '
# How the pane's two errors of a rehearsal begin: no Claude Code there, and one that is not signed in (AddIn/ClaudeStream.cs).
$PaneErrors = '^(Claude Code was not found at |You are not signed in to Claude Code\.)'
$Choices = 'RehearsalMark|GlobalRegistrationEnabled|\\Tuning\\(Desired\\|OstEnabled )|\\Prompts\\|\\Registered '

# =================================================================================================
# PURE DECISIONS. -SelfTest pins them.
# =================================================================================================

# What the stand-in answers one request with: Status, and File, Location or Json. $Config is rehearsal.json.
function Get-Answer {
    param([string] $HostName, [string] $Path, [string] $IfNoneMatch, [string] $ETag, [object] $Config, [string] $Runtime = 'served')
    if ($HostName -eq 'api.github.com' -and $Path -eq $Config.latestPath) {
        if ($IfNoneMatch -and $IfNoneMatch.Contains($ETag.Trim('W', '/', '"'))) { return [pscustomobject]@{ Status = 304; Json = $false; Location = $null; File = $null } }
        return [pscustomobject]@{ Status = 200; Json = $true; Location = $null; File = $null }
    }
    if ($HostName -eq 'github.com' -and $Path -eq $Config.downloadPath) {
        return [pscustomobject]@{ Status = 302; Json = $false; Location = 'https://release-assets.githubusercontent.com/github-production-release-asset/1/rehearsal?sp=r&spr=https'; File = $null }
    }
    if ($HostName -eq 'release-assets.githubusercontent.com' -and $Path -eq '/github-production-release-asset/1/rehearsal') {
        return [pscustomobject]@{ Status = 200; Json = $false; Location = $null; File = $Config.candidateFile }
    }
    if ($HostName -eq 'builds.dotnet.microsoft.com' -and $Path -eq $Config.runtimePath) {
        if ($Runtime -eq 'refused') { return [pscustomobject]@{ Status = 503; Json = $false; Location = $null; File = $null } }
        return [pscustomobject]@{ Status = 200; Json = $false; Location = $null; File = $Config.runtimeFile; Stalls = ($Runtime -eq 'stalls') }
    }
    return [pscustomobject]@{ Status = 404; Json = $false; Location = $null; File = $null }
}

# What differs between two lists of 'name = value' lines: the values gone or changed, and the new ones.
function Compare-Lines {
    param([string[]] $Before, [string[]] $After)
    $now = @{}
    foreach ($l in @($After)) { if ($l) { $at = $l.IndexOf(' = '); $now[$l.Substring(0, $at)] = $l.Substring($at + 3) } }
    $was = @{}
    $lost = @()
    foreach ($l in @($Before)) {
        if (-not $l) { continue }
        $at = $l.IndexOf(' = ')
        $name = $l.Substring(0, $at)
        $was[$name] = $true
        if (-not $now.ContainsKey($name)) { $lost += "$name is gone" }
        elseif ($now[$name] -cne $l.Substring($at + 3)) { $lost += "$name was $($l.Substring($at + 3)), is $($now[$name])" }
    }
    return [pscustomobject]@{ Lost = @($lost); New = @(@($now.Keys) | Where-Object { -not $was.ContainsKey($_) } | Sort-Object) }
}

# Whether a line of the pane or of Settings is the version line of -Version: 'v3.2.0.1866 - checked 1m ago'.
# Whether what is read on screen goes on to the last three words of a text. Only letters and digits are compared.
function Test-ErrorIsWhole([string] $Text, [string] $Read) {
    $words = @($Text -split '\W+' | Where-Object { $_ })
    $end = (@($words | Select-Object -Last 3) -join '').ToLowerInvariant()
    return ($words.Count -ge 3 -and (($Read -replace '\W', '').ToLowerInvariant()).Contains($end))
}
function Test-VersionLine {
    param([string] $Text, [string] $Version)
    return [bool]($Text -match ('^v' + [regex]::Escape($Version) + '(\s|$)'))
}

# What Claude Code's two files hold: OutlookAI's command, its rule, and what is not OutlookAI's.
function Get-ClaudeEntry([string] $ClaudeJson, [string] $SettingsJson) {
    $e = [ordered]@{ command = ''; rule = $false; otherServer = $false; otherRule = $false }
    if ($ClaudeJson) {
        $servers = ($ClaudeJson | ConvertFrom-Json).mcpServers
        if ($servers -and $servers.PSObject.Properties['outlookai']) { $e.command = [string]$servers.outlookai.command }
        $e.otherServer = [bool]($servers -and $servers.PSObject.Properties['other'] -and [string]$servers.other.command -eq $OtherServer)
    }
    if ($SettingsJson) {
        $allow = @(($SettingsJson | ConvertFrom-Json).permissions.allow)
        $e.rule = $allow -ccontains 'mcp__outlookai__*'
        $e.otherRule = $allow -ccontains $OtherRule
    }
    return [pscustomobject]$e
}

# The same of Codex's config.toml, read by its tables: this needs four values, no TOML reader.
function Get-CodexEntry([string] $Toml) {
    $e = [ordered]@{ command = ''; approval = ''; otherServer = $false }
    $table = ''
    foreach ($line in ($Toml -split "`r?`n")) {
        $t = $line.Trim()
        if ($t.StartsWith('[')) { $table = $t; continue }
        $m = [regex]::Match($t, '^([A-Za-z_]+)\s*=\s*(.+)$')
        if (-not $m.Success) { continue }
        $v = $m.Groups[2].Value.Trim().Trim('"').Trim("'").Replace('\\', '\')
        if ($table -eq '[mcp_servers.outlookai]' -and $m.Groups[1].Value -eq 'command') { $e.command = $v }
        if ($table -eq '[mcp_servers.outlookai]' -and $m.Groups[1].Value -eq 'default_tools_approval_mode') { $e.approval = $v }
        if ($table -eq '[mcp_servers.other]' -and $m.Groups[1].Value -eq 'command') { $e.otherServer = ($v -eq $OtherServer) }
    }
    return [pscustomobject]$e
}

function Invoke-SelfTest {
    Start-SelfTest
    $c = [pscustomobject]@{ latestPath = '/repos/a/b/releases/latest'; downloadPath = '/a/b/releases/download/v2/x.exe'; candidateFile = 'x.exe'; runtimePath = '/dotnet/r.zip'; runtimeFile = 'r.zip' }
    $etag = 'W/"abc"'
    $a = Get-Answer 'api.github.com' '/repos/a/b/releases/latest' '' $etag $c
    Assert-SelfTestTrue 'the latest release is answered with its JSON' ($a.Status -eq 200 -and $a.Json)
    Assert-SelfTestEqual 'and with 304 when the updater already has it, also without the W/' 304 (Get-Answer 'api.github.com' '/repos/a/b/releases/latest' '"abc"' $etag $c).Status
    Assert-SelfTestEqual 'another ETag gets the JSON' 200 (Get-Answer 'api.github.com' '/repos/a/b/releases/latest' '"x"' $etag $c).Status
    $a = Get-Answer 'github.com' '/a/b/releases/download/v2/x.exe' '' $etag $c
    Assert-SelfTestTrue 'the installer''s address answers 302 to the assets host, as GitHub does' ($a.Status -eq 302 -and $a.Location.StartsWith('https://release-assets.githubusercontent.com/'))
    $to = [Uri]$a.Location
    Assert-SelfTestEqual 'and that address is the installer' 'x.exe' (Get-Answer $to.Host $to.AbsolutePath '' $etag $c).File
    Assert-SelfTestEqual 'the runtime package is served under Microsoft''s own name' 'r.zip' (Get-Answer 'builds.dotnet.microsoft.com' '/dotnet/r.zip' '' $etag $c).File
    Assert-SelfTestEqual 'or refused, where the run is about that' 503 (Get-Answer 'builds.dotnet.microsoft.com' '/dotnet/r.zip' '' $etag $c 'refused').Status
    Assert-SelfTestTrue 'or stops half-way' (Get-Answer 'builds.dotnet.microsoft.com' '/dotnet/r.zip' '' $etag $c 'stalls').Stalls
    Assert-SelfTestTrue 'and then only the runtime' (-not (Get-Answer $to.Host $to.AbsolutePath '' $etag $c 'stalls').Stalls)
    Assert-SelfTestEqual 'anything else is 404' 404 (Get-Answer 'github.com' '/a/b/other' '' $etag $c).Status
    Assert-SelfTestEqual 'and so is one host''s path on another' 404 (Get-Answer 'github.com' '/dotnet/r.zip' '' $etag $c).Status

    $d = Compare-Lines @('k\a = 1', 'k\b = x = y') @('k\b = x = y', 'k\a = 1', 'k\c = 3')
    Assert-SelfTestTrue 'nothing lost when every value is still there, an equals sign in one too' (@($d.Lost).Count -eq 0 -and $d.New -contains 'k\c')
    $d = Compare-Lines @('k\OutlookAI\Mcp\Status = 1', 'k\OutlookAI\Mcp\StatusBox = 1') @()
    Assert-SelfTestEqual 'what the released version noted for itself may go, and nothing else' 'k\OutlookAI\Mcp\StatusBox is gone' (@($d.Lost | Where-Object { $_ -notmatch $OldNotes }) -join '; ')
    $d = Compare-Lines @('k\a = 1', 'k\b = 2') @('k\a = 0')
    Assert-SelfTestTrue 'a changed value and one that is gone are both lost' (@($d.Lost).Count -eq 2)
    Assert-SelfTestTrue 'the version line is known by its version' ((Test-VersionLine 'v3.2.0.7 - checked 1m ago' '3.2.0.7') -and (Test-VersionLine 'v3.2.0.7' '3.2.0.7'))
    Assert-SelfTestTrue 'and another version''s is not' (-not (Test-VersionLine 'v3.2.0.71 - checked' '3.2.0.7') -and -not (Test-VersionLine 'v3.1.0.325' '3.2.0.7'))
    $texts = [System.IO.File]::ReadAllText((Join-Path $PSScriptRoot '..\..\McpServer\OutlookAI.Core\AddIn\ClaudeStream.cs'))
    $begins = @(@('NotInstalled\(string path\)\s*\{\s*return "([^"\\]+)', 'NotSignedIn =\s*"([^"\\]+)') | ForEach-Object { [regex]::Match($texts, $_).Groups[1].Value })
    Assert-SelfTestEqual 'the pane''s two errors of a rehearsal are known by the words the product has for them' 2 @($begins | Where-Object { $_ -match $PaneErrors }).Count
    $error5 = "Claude Code is not authenticated.`n`nThen sign in with your Claude subscription in the browser and try again."
    Assert-SelfTestTrue 'an error read to its last words is whole' (Test-ErrorIsWhole $error5 'Claude Code is not authenticated. Then sign in with your Claude subscription in the browser and try again')
    Assert-SelfTestTrue 'and one that ends in dots is not' (-not (Test-ErrorIsWhole $error5 'Claude Code is not authenticated. Then sign in with your Claude subscription in th...'))
    $j = '{"mcpServers":{"outlookai":{"command":"C:\\x\\s.exe"},"other":{"command":"C:\\Tools\\other-server.exe"}}}'
    $e = Get-ClaudeEntry $j '{"permissions":{"allow":["Bash(git status)","mcp__outlookai__*"]}}'
    Assert-SelfTestTrue 'Claude Code''s entry, its rule and what is somebody else''s are read' ($e.command -eq 'C:\x\s.exe' -and $e.rule -and $e.otherServer -and $e.otherRule)
    $e = Get-ClaudeEntry '{"numStartups":1}' ''
    Assert-SelfTestTrue 'and that there is none' ($e.command -eq '' -and -not $e.rule -and -not $e.otherServer)
    $e = Get-CodexEntry "[mcp_servers.other]`ncommand = 'C:\Tools\other-server.exe'`n[mcp_servers.outlookai]`ncommand = `"C:\\x\\s.exe`"`ndefault_tools_approval_mode = `"approve`"`n[mcp_servers.outlookai.tools.send]`ncommand = `"no`"`n"
    Assert-SelfTestTrue 'Codex''s too' ($e.command -eq 'C:\x\s.exe' -and $e.approval -eq 'approve' -and $e.otherServer)
    Assert-SelfTestEqual 'and that there is none' '' (Get-CodexEntry "model = `"x`"`n").command
    Test-Practice
    exit (Complete-SelfTest)
}
if ($SelfTest) { Invoke-SelfTest }

# =================================================================================================
# THE GUARD, before anything else.
# =================================================================================================
. (Join-Path $PSScriptRoot 'OutlookMapiInterop.ps1')
Assert-TestbedGuest -ExpectedUser $ExpectedUser
if ($env:COMPUTERNAME -notmatch '^OAI-(UN)?INDEXED') { throw "REFUSING TO RUN on $($env:COMPUTERNAME): only an Outlook guest, never the build VM or the Exchange VM." }
if (-not $Phase) { throw 'say which -Phase.' }
if (-not $Execute) { Write-Host "DRY RUN - would run $Phase in $Dir"; exit 0 }

$config = [System.IO.File]::ReadAllText((Join-Path $Dir 'rehearsal.json')) | ConvertFrom-Json
$results = Join-Path $Dir 'results'
$state = Join-Path $Dir 'state'
$serverLog = Join-Path $results 'github-stand-in.log'
# What the stand-in does with Microsoft's runtime package from now on: served, refused or stalls.
$runtimeSwitch = Join-Path $state 'runtime-answer'
foreach ($d in @($results, $state)) { New-Item -ItemType Directory -Force -Path $d | Out-Null }

# =================================================================================================
# THE STAND-IN FOR GITHUB.
# =================================================================================================
if ($Phase -eq 'Serve') {
    $json = [System.IO.File]::ReadAllBytes((Join-Path $Dir 'latest.json'))
    $sha = [System.Security.Cryptography.SHA256]::Create()
    $etag = 'W/"' + (([BitConverter]::ToString($sha.ComputeHash($json))) -replace '-', '').ToLowerInvariant() + '"'
    $listener = New-Object System.Net.HttpListener
    $listener.Prefixes.Add('https://+:443/')
    $listener.Start()
    $held = @()
    while ($true) {
        $ctx = $listener.GetContext()
        $rq = $ctx.Request
        $rs = $ctx.Response
        $sent = 0L
        $status = 0
        $began = [DateTime]::UtcNow
        $line = [ordered]@{ utc = $began.ToString('o'); method = $rq.HttpMethod; host = $rq.Url.Host; path = $rq.Url.AbsolutePath; agent = [string]$rq.UserAgent; ifNoneMatch = [string]$rq.Headers['If-None-Match']; status = 0; bytes = 0; ms = 0 }
        try {
            $answer = Get-Answer -HostName $rq.Url.Host -Path $rq.Url.AbsolutePath -IfNoneMatch ([string]$rq.Headers['If-None-Match']) -ETag $etag -Config $config -Runtime ([System.IO.File]::ReadAllText($runtimeSwitch))
            $status = $answer.Status
            $rs.StatusCode = $status
            if ($rq.Url.Host -eq 'api.github.com' -and $status -ne 404) { $rs.Headers['ETag'] = $etag }
            if ($answer.Location) { $rs.RedirectLocation = $answer.Location }
            if ($answer.Json) {
                $rs.ContentType = 'application/json; charset=utf-8'
                $rs.ContentLength64 = $json.Length
                $rs.OutputStream.Write($json, 0, $json.Length)
                $sent = $json.Length
            }
            if ($answer.File) {
                $file = [System.IO.File]::OpenRead((Join-Path $Dir $answer.File))
                try {
                    $rs.ContentType = 'application/octet-stream'
                    $rs.ContentLength64 = $file.Length
                    if ($answer.Stalls) {
                        # Half of it, and the connection stays open with nothing more in it until this server ends.
                        $half = New-Object byte[] ([int]($file.Length / 2))
                        $sent = $file.Read($half, 0, $half.Length)
                        $rs.OutputStream.Write($half, 0, [int]$sent)
                        $rs.OutputStream.Flush()
                        $held += $rs
                        $status = 'STALLED'
                    }
                    else {
                        $file.CopyTo($rs.OutputStream, 1048576)
                        $sent = $file.Length
                    }
                }
                finally { $file.Dispose() }
            }
        }
        catch { $status = "FAILED $($_.Exception.Message)" }
        finally { if ($status -ne 'STALLED') { try { $rs.Close() } catch { } } }
        $line.status = $status
        $line.bytes = $sent
        $line.ms = [int]([DateTime]::UtcNow - $began).TotalMilliseconds
        [System.IO.File]::AppendAllText($serverLog, (($line | ConvertTo-Json -Compress) + "`r`n"))
    }
}

# =================================================================================================
# WHAT THE PHASES SHARE.
# =================================================================================================
$script:checks = New-Object System.Collections.Generic.List[object]
$script:facts = [ordered]@{ phase = $Phase; guestStartUtc = [DateTime]::UtcNow.ToString('o') }
function Add-Check([string] $What, [bool] $Ok, [string] $Seen) {
    $script:checks.Add([pscustomobject]@{ what = $What; ok = $Ok; seen = $Seen })
    $mark = 'FAIL'
    if ($Ok) { $mark = 'ok  ' }
    Write-Host ("  {0} {1} {2} - {3}" -f (Get-Date -Format 'HH:mm:ss'), $mark, $What, $Seen)
}
function Note([string] $Text) { Write-Host ("  {0}      {1}" -f (Get-Date -Format 'HH:mm:ss'), $Text) }

function Read-ServerLog { return Read-JsonLines $serverLog }

# Every value under a key as 'path\name = value', its subkeys' too.
function Get-SettingLines([string] $Path) {
    $lines = @()
    if (-not (Test-Path -LiteralPath $Path)) { return $lines }
    $keys = @(Get-Item -LiteralPath $Path) + @(Get-ChildItem -LiteralPath $Path -Recurse -ErrorAction SilentlyContinue)
    foreach ($k in $keys) {
        foreach ($n in $k.GetValueNames()) {
            $v = $k.GetValue($n, $null, 'DoNotExpandEnvironmentNames')
            if ($v -is [byte[]]) { $v = [BitConverter]::ToString($v) }
            $lines += ('{0}\{1} = {2}' -f $k.Name, $n, ((@($v) -join '|') -replace "[\r\n]+", '\n'))
        }
    }
    return @($lines | Sort-Object)
}

function Get-InstalledState {
    $s = [ordered]@{}
    $u = Get-ItemProperty -LiteralPath $UninstallKey -ErrorAction SilentlyContinue
    if ($u) { $s.version = [string]$u.DisplayVersion } else { $s.version = '' }
    $a = Get-ItemProperty -LiteralPath $AddInKey -ErrorAction SilentlyContinue
    if ($a) { $s.manifest = [string]$a.Manifest; $s.loadBehavior = [int]$a.LoadBehavior } else { $s.manifest = ''; $s.loadBehavior = -1 }
    $s.files = [ordered]@{}
    foreach ($f in @('OutlookAI.dll', 'McpServer\OutlookAI.McpServer.exe', 'McpServer\OutlookAI.ComHost.exe', 'RuntimeSetup\OutlookAI.RuntimeSetup.exe', 'RegisterAI\RegisterAI.exe')) {
        $p = Join-Path $SetupDir $f
        if (Test-Path -LiteralPath $p) { $s.files[$f] = [string](Get-Item -LiteralPath $p).VersionInfo.FileVersion } else { $s.files[$f] = '' }
    }
    $url = ConvertTo-InclusionUrl ([string]$s.manifest)
    $s.trustEntries = @(Get-InclusionEntries $InclusionKey | Where-Object { Test-SameInclusionUrl $_.Url $url }).Count
    $s.trustedPublishers = @(Get-ChildItem Cert:\CurrentUser\TrustedPublisher -ErrorAction SilentlyContinue | ForEach-Object { $_.Thumbprint })
    $s.privateRuntimes = @(Get-ChildItem -LiteralPath (Join-Path $env:LOCALAPPDATA 'OutlookAI\dotnet\shared\Microsoft.NETCore.App') -Directory -ErrorAction SilentlyContinue | ForEach-Object { $_.Name })
    return $s
}

# What the AI apps' own files hold now, and a copy of them in the results.
function Get-AppEntries([string] $Label) {
    $read = @{}
    foreach ($f in @(@('claude.json', '.claude.json'), @('claude-settings.json', '.claude\settings.json'), @('codex-config.toml', '.codex\config.toml'))) {
        $at = Join-Path $env:USERPROFILE $f[1]
        $read[$f[0]] = ''
        if (Test-Path -LiteralPath $at) { $read[$f[0]] = [System.IO.File]::ReadAllText($at); Copy-Item -LiteralPath $at -Destination (Join-Path $results "$Label-$($f[0])") -Force }
    }
    $c = Get-ClaudeEntry $read['claude.json'] $read['claude-settings.json']
    $x = Get-CodexEntry $read['codex-config.toml']
    $text = "Claude Code: command '$($c.command)', runs the tools without asking $($c.rule); Codex: command '$($x.command)', approval '$($x.approval)'"
    return [pscustomobject]@{ Claude = $c; Codex = $x; Text = $text; Others = ($c.otherServer -and $c.otherRule -and $x.otherServer) }
}
# The copy 3.1.0.325 kept of Claude Code's configuration goes once the new version is registered there, and stays till then.
function Add-OldCopyCheck([bool] $Gone) {
    Add-Check "the released version's copy of Claude Code's configuration $(if ($Gone) { 'is gone' } else { 'is still there' })" ((Test-Path -LiteralPath $ClaudeCopy) -ne $Gone) $ClaudeCopy
}
# Whether Claude Code holds the installed server's entry and its rule, or neither of them.
function Test-ClaudeEntry($Entry, [bool] $On) {
    if ($On) { return ($Entry.command -eq $ServerExe -and $Entry.rule) }
    return ($Entry.command -eq '' -and -not $Entry.rule)
}

function Complete-Phase {
    foreach ($l in @(Get-ChildItem -Path (Join-Path $env:TEMP '*etup Log *.txt'), (Join-Path $env:TEMP 'Uninstall Log *.txt') -ErrorAction SilentlyContinue)) { Copy-Item -LiteralPath $l.FullName -Destination $results -Force -ErrorAction SilentlyContinue }
    $bad = @($script:checks | Where-Object { -not $_.ok })
    $script:facts.checks = @($script:checks.ToArray())
    $script:facts.ok = ($bad.Count -eq 0 -and $script:checks.Count -gt 0)
    [System.IO.File]::WriteAllText((Join-Path $results "$Phase.json"), ($script:facts | ConvertTo-Json -Depth 8))
    Write-Host "PHASE $Phase $($script:checks.Count) check(s), $($bad.Count) failed"
    if ($script:facts.ok) { exit 0 }
    exit 1
}

# =================================================================================================
# PREPARE: elevated, no desktop.
# =================================================================================================
if ($Phase -eq 'Prepare') {
    Assert-Elevated 'it writes the hosts file, a machine certificate and a SYSTEM task.'
    Assert-OutlookNotRunning 'the checkpoint holds Outlook closed; something started it.'
    $script:facts.windows = [Environment]::OSVersion.VersionString
    $script:facts.outlook = [string](Get-Item -LiteralPath $OutlookExe).VersionInfo.ProductVersion
    $script:facts.checkpointHeld = Get-InstalledState
    # Windows would set the frozen clock to today some 38 minutes after the restore (runbook section 4.5c).
    $hold = @(Invoke-NativeCommand { & powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File (Join-Path $Dir 'Set-GuestClockHold.ps1') -Execute 2>&1 }) -join ' '
    Add-Check 'the frozen clock is held' ($LASTEXITCODE -eq 0) "$([DateTime]::UtcNow.ToString('u')), $hold"

    # OutlookAI out, as if it never was here. The checkpoint's add-in was installed elevated, so its uninstaller is run so.
    $un = Join-Path $SetupDir 'unins000.exe'
    if (Test-Path -LiteralPath $un) {
        $p = Start-Process -FilePath $un -ArgumentList '/VERYSILENT', '/NORESTART', '/SUPPRESSMSGBOXES' -PassThru
        [void]$p.WaitForExit(120000)
        $until = (Get-Date).AddSeconds(30)
        while ((Test-Path -LiteralPath $UninstallKey) -and (Get-Date) -lt $until) { Start-Sleep -Milliseconds 500 }
    }
    foreach ($k in @($AppKey, $AddInKey, $UninstallKey)) { if (Test-Path -LiteralPath $k) { Remove-Item -LiteralPath $k -Recurse -Force } }
    $folder = Join-Path $env:LOCALAPPDATA 'OutlookAI'
    if (Test-Path -LiteralPath $folder) { Remove-Item -LiteralPath $folder -Recurse -Force }
    foreach ($e in @(Get-InclusionEntries $InclusionKey | Where-Object { $_.Url -like '*OutlookAI*' })) { Remove-Item -LiteralPath "HKCU:\$InclusionKey\$($e.Name)" -Recurse -Force }
    foreach ($cert in @(Get-ChildItem Cert:\CurrentUser\TrustedPublisher -ErrorAction SilentlyContinue | Where-Object { $_.Subject -like '*OutlookAI*' })) { Remove-Item -LiteralPath $cert.PSPath -Force }
    foreach ($f in @(Get-ChildItem -Path (Join-Path $env:TEMP 'OutlookAI-*.exe') -ErrorAction SilentlyContinue)) { Remove-Item -LiteralPath $f.FullName -Force }
    $left = Get-InstalledState
    Add-Check 'OutlookAI is not on this machine' (-not $left.version -and -not $left.manifest -and -not (Test-Path -LiteralPath $folder) -and -not (Test-Path -LiteralPath $AppKey)) "version '$($left.version)', manifest '$($left.manifest)', $(@(Get-InclusionEntries $InclusionKey).Count) VSTO trust entr(y/ies) of others"
    Add-Check 'no Claude Code here' (-not (Test-Path -LiteralPath $ClaudeExe)) $ClaudeExe
    if ($config.aiApps) {
        # The two apps where their own installers put them, and what a person had in them before OutlookAI.
        New-Item -ItemType Directory -Force -Path $AppsDir, (Join-Path $env:USERPROFILE '.claude') | Out-Null
        foreach ($f in @('claude.exe', 'codex.exe')) { Move-Item -LiteralPath (Join-Path $Dir $f) -Destination (Join-Path $AppsDir $f) }
        [System.IO.File]::WriteAllText((Join-Path $env:USERPROFILE '.claude\settings.json'), "{`"permissions`":{`"allow`":[`"$OtherRule`"]}}")
        $said = @(Invoke-NativeCommand { & $ClaudeExe mcp add --scope user other -- $OtherServer 2>&1 })
        $said += @(Invoke-NativeCommand { & $CodexExe mcp add other -- $OtherServer 2>&1 })
        if ($config.claudeCode -eq 'on') { $said += @(Invoke-NativeCommand { & $ClaudeExe mcp add --scope user outlookai -- $ReleasedClaudeCommand 2>&1 }) }
        # The released version finds its entry right and makes no copy, so it is laid here as that version would have.
        Copy-Item -LiteralPath (Join-Path $env:USERPROFILE '.claude.json') -Destination $ClaudeCopy
        $e = Get-AppEntries 'before'
        $wanted = ''
        if ($config.claudeCode -eq 'on') { $wanted = $ReleasedClaudeCommand }
        Add-Check 'Claude Code and Codex are here, with a server of somebody else''s' ($e.Others -and $e.Claude.command -eq $wanted -and $e.Codex.command -eq '') "$($e.Text); $($said -join ' ')"
    }

    # No window at all, not a hidden one: with a window of an administrator's in front, Windows drops this script's clicks.
    $line = "`$s = New-Object System.Diagnostics.ProcessStartInfo '$ServerExe'; `$s.UseShellExecute = `$false; `$s.CreateNoWindow = `$true; `$s.RedirectStandardInput = `$true; `$s.RedirectStandardOutput = `$true; `$p = [System.Diagnostics.Process]::Start(`$s); while ((Test-Path -LiteralPath '$AdminServerFlag') -and -not `$p.HasExited) { Start-Sleep -Milliseconds 250 }; if (-not `$p.HasExited) { `$p.Kill() }"
    Register-ScheduledTask -TaskName $AdminServerTask -Force -Action (New-ScheduledTaskAction -Execute 'conhost.exe' -Argument "--headless powershell.exe -NoProfile -NonInteractive -EncodedCommand $([Convert]::ToBase64String([System.Text.Encoding]::Unicode.GetBytes($line)))") `
        -Principal (New-ScheduledTaskPrincipal -UserId "$env:USERDOMAIN\$env:USERNAME" -LogonType Interactive -RunLevel Highest) `
        -Settings (New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries) | Out-Null

    # A PC with 3.1.0.325 has the .NET of that version machine-wide, and not the new one's: this guest has both, for the live tier.
    $major = ([version]$config.runtimeVersion).Major
    $aside = Join-Path $state 'dotnet-aside'
    New-Item -ItemType Directory -Force -Path $aside | Out-Null
    foreach ($d in @('host\fxr', 'shared\Microsoft.NETCore.App', 'shared\Microsoft.WindowsDesktop.App', 'shared\Microsoft.AspNetCore.App')) {
        foreach ($f in @(Get-ChildItem -LiteralPath (Join-Path $env:ProgramFiles "dotnet\$d") -Directory -Filter "$major.*" -ErrorAction SilentlyContinue)) { Move-Item -LiteralPath $f.FullName -Destination (Join-Path $aside "$($d.Replace('\', '-'))-$($f.Name)") }
    }
    $dotnets = @(Get-ChildItem -LiteralPath (Join-Path $env:ProgramFiles 'dotnet\shared\Microsoft.NETCore.App') -Directory -ErrorAction SilentlyContinue | ForEach-Object { $_.Name })
    Add-Check "no .NET $major is here for every user" (@($dotnets | Where-Object { $_ -like "$major.*" }).Count -eq 0 -and -not $env:DOTNET_ROOT) "machine-wide: $($dotnets -join ', ')"
    [System.IO.File]::WriteAllText($runtimeSwitch, [string]$config.runtime)

    # Four names, one certificate that only this machine trusts, and the server.
    $cert = New-SelfSignedCertificate -DnsName $ServedHosts -CertStoreLocation Cert:\LocalMachine\My -NotAfter (Get-Date).AddYears(1)
    $root = New-Object System.Security.Cryptography.X509Certificates.X509Store('Root', 'LocalMachine')
    $root.Open('ReadWrite'); $root.Add($cert); $root.Close()
    $bind = @(Invoke-NativeCommand { & netsh.exe http add sslcert ipport=0.0.0.0:443 "certhash=$($cert.Thumbprint)" 'appid={5a2c9d0e-6f3b-4f6e-9a51-0e4b7c1d2f88}' certstorename=MY 2>&1 }) -join ' '
    $hosts = Join-Path $env:SystemRoot 'System32\drivers\etc\hosts'
    [System.IO.File]::AppendAllText($hosts, "`r`n" + ((@($ServedHosts | ForEach-Object { "127.0.0.1 $_" })) -join "`r`n") + "`r`n")
    [void](Invoke-NativeCommand { & ipconfig.exe /flushdns 2>&1 })
    $line = "-NoProfile -NonInteractive -ExecutionPolicy Bypass -File `"$PSCommandPath`" -Phase Serve -Dir `"$Dir`" -Execute -ExpectedUser `"$($env:COMPUTERNAME)$`""
    Register-ScheduledTask -TaskName $ServerTask -Force -Action (New-ScheduledTaskAction -Execute 'powershell.exe' -Argument $line) `
        -Principal (New-ScheduledTaskPrincipal -UserId 'SYSTEM' -LogonType ServiceAccount -RunLevel Highest) `
        -Settings (New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -ExecutionTimeLimit ([TimeSpan]::Zero)) | Out-Null
    Start-ScheduledTask -TaskName $ServerTask
    $tag = ''
    $why = ''
    $until = (Get-Date).AddSeconds(60)
    while (-not $tag -and (Get-Date) -lt $until) {
        try {
            [System.Net.ServicePointManager]::SecurityProtocol = [System.Net.SecurityProtocolType]::Tls12
            $tag = [string]((Invoke-WebRequest -Uri "https://api.github.com$($config.latestPath)" -UseBasicParsing -TimeoutSec 20).Content | ConvertFrom-Json).tag_name
        }
        catch { $why = $_.Exception.Message; Start-Sleep -Seconds 2 }
    }
    Add-Check 'the stand-in for GitHub answers, over a certificate this machine trusts' ($tag -eq $config.candidateTag) "the latest release is '$tag' $why; netsh: $bind"
    Start-Sleep -Seconds 5
    Add-Check 'the hosts file keeps the four names' ([System.IO.File]::ReadAllText($hosts).Contains('127.0.0.1 builds.dotnet.microsoft.com')) $hosts
    $sig = Get-AuthenticodeSignature -LiteralPath (Join-Path $Dir $config.candidateFile)
    $script:facts.candidateSignature = [ordered]@{ status = [string]$sig.Status; signer = $sig.SignerCertificate.Thumbprint; timestamper = [string]$sig.TimeStamperCertificate.Subject; timestamperFrom = [string]$sig.TimeStamperCertificate.NotBefore; clock = [string](Get-Date) }
    Note "the candidate's signature by this machine's clock and roots: $($sig.Status)"
    Complete-Phase
}
if ($Phase -eq 'PracticeGround') {
    try { Invoke-PracticeGround } catch { Add-Check 'the ground is prepared to its end' $false "$($_.Exception.Message) at $(Split-Path -Leaf ([string]$_.InvocationInfo.ScriptName)) line $($_.InvocationInfo.ScriptLineNumber)" }
    Complete-Phase
}

# =================================================================================================
# THE DESKTOP: UI Automation, a real pointer, real keys, pictures.
# =================================================================================================
Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes, System.Drawing, System.Windows.Forms
. (Join-Path $PSScriptRoot 'OutlookDialogUia.ps1')
$pointerSource = @'
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;
public static class OaiRehearsalDesk {
    [DllImport("user32.dll")] static extern bool SetCursorPos(int x, int y);
    [DllImport("user32.dll")] static extern void mouse_event(uint flags, uint dx, uint dy, uint data, UIntPtr extra);
    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)] struct DEVMODE {
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 32)] public string Device; public ushort Spec, Driver, Size, Extra; public uint Fields;
        public int X, Y; public uint Orientation, Fixed; public short Color, Duplex, YRes, TrueType, Collate;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 32)] public string Form; public ushort LogPixels; public uint Bits, Width, Height, Flags, Hertz;
        public uint Icm1, Icm2, Media, Dither, Reserved1, Reserved2, Panning1, Panning2;
    }
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern bool EnumDisplaySettingsW(string device, int mode, ref DEVMODE d);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int ChangeDisplaySettingsW(ref DEVMODE d, uint flags);
    // The screen at a size it offers, for this session: 0 is done, and so is a screen that has the size already.
    public static int SetScreen(int width, int height) {
        DEVMODE d = new DEVMODE(); d.Size = (ushort)Marshal.SizeOf(typeof(DEVMODE));
        if (EnumDisplaySettingsW(null, -1, ref d) && d.Width == width && d.Height == height) { return 0; }
        for (int n = 0; EnumDisplaySettingsW(null, n, ref d); n++) { if (d.Width == width && d.Height == height) { return ChangeDisplaySettingsW(ref d, 0); } }
        return -99;
    }
    // Windows' own scale of the first screen in per cent, set as Settings sets it: at once, for this session. Its two calls
    // (types -3 and -4 of DisplayConfig's device info) are in no header; Settings itself makes them. Returns the scale the
    // screen has then, 0 when Windows refused to say.
    [DllImport("user32.dll")] static extern int GetDisplayConfigBufferSizes(uint flags, out uint paths, out uint modes);
    [DllImport("user32.dll")] static extern int QueryDisplayConfig(uint flags, ref uint paths, byte[] path, ref uint modes, byte[] mode, IntPtr topology);
    [DllImport("user32.dll")] static extern int DisplayConfigGetDeviceInfo(byte[] packet);
    [DllImport("user32.dll")] static extern int DisplayConfigSetDeviceInfo(byte[] packet);
    static readonly int[] Scales = { 100, 125, 150, 175, 200, 225, 250, 300, 350, 400, 450, 500 };
    public static int SetScale(int percent) {
        uint paths, modes;
        if (GetDisplayConfigBufferSizes(2, out paths, out modes) != 0 || paths == 0) { return 0; }
        byte[] path = new byte[paths * 72], mode = new byte[modes * 64];
        if (QueryDisplayConfig(2, ref paths, path, ref modes, mode, IntPtr.Zero) != 0) { return 0; }
        byte[] get = new byte[32], set = new byte[24];
        BitConverter.GetBytes(-3).CopyTo(get, 0); BitConverter.GetBytes(32).CopyTo(get, 4); Array.Copy(path, 0, get, 8, 12);
        BitConverter.GetBytes(-4).CopyTo(set, 0); BitConverter.GetBytes(24).CopyTo(set, 4); Array.Copy(path, 0, set, 8, 12);
        if (DisplayConfigGetDeviceInfo(get) != 0) { return 0; }
        int least = BitConverter.ToInt32(get, 20), now = BitConverter.ToInt32(get, 24), most = BitConverter.ToInt32(get, 28);
        int want = Array.IndexOf(Scales, percent) + least;
        if (want >= least && want <= most && want != now) {
            BitConverter.GetBytes(want).CopyTo(set, 20);
            if (DisplayConfigSetDeviceInfo(set) != 0 || DisplayConfigGetDeviceInfo(get) != 0) { return 0; }
            now = BitConverter.ToInt32(get, 24);
        }
        return Scales[now - least];
    }
    // From here on this thread sees the screen's own pixels at any scale, as Outlook does: -4 is per monitor, version 2.
    [DllImport("user32.dll")] static extern IntPtr SetThreadDpiAwarenessContext(IntPtr context);
    public static bool SeePixels() { return SetThreadDpiAwarenessContext((IntPtr)(-4)) != IntPtr.Zero; }
    public static void Move(int x, int y) { SetCursorPos(x, y); }
    public static void Click(int x, int y) {
        SetCursorPos(x, y); System.Threading.Thread.Sleep(150);
        Press();
    }
    [DllImport("user32.dll")] static extern IntPtr GetForegroundWindow();
    public static IntPtr Front() { return GetForegroundWindow(); }
    // Holds a program still, and lets it go on.
    [DllImport("ntdll.dll")] public static extern int NtSuspendProcess(IntPtr process);
    [DllImport("ntdll.dll")] public static extern int NtResumeProcess(IntPtr process);
    // The left button, where the pointer is.
    public static void Press() { mouse_event(2, 0, 0, 0, UIntPtr.Zero); System.Threading.Thread.Sleep(60); mouse_event(4, 0, 0, 0, UIntPtr.Zero); }
    // Every window a person can see, the ones another window owns too, the front one first.
    public static IntPtr[] Visible() {
        List<IntPtr> found = new List<IntPtr>();
        OutlookAI.Core.AddIn.NativeWindows.EnumWindows(delegate(IntPtr h, IntPtr l) {
            OutlookAI.Core.AddIn.NativeWindows.RECT r;
            if (OutlookAI.Core.AddIn.NativeWindows.IsWindowVisible(h) && OutlookAI.Core.AddIn.NativeWindows.GetWindowRect(h, out r)
                && r.Right - r.Left > 1 && r.Bottom - r.Top > 1) { found.Add(h); }
            return true;
        }, IntPtr.Zero);
        return found.ToArray();
    }
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetWindowTextW(IntPtr h, StringBuilder text, int max);
    [DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr parent, OutlookAI.Core.AddIn.NativeWindows.EnumWindowsProc callback, IntPtr l);
    // What Windows itself holds as a window's text: read without asking the window's program, so a busy one is no wait.
    public static string TextOf(IntPtr h) { StringBuilder b = new StringBuilder(2048); GetWindowTextW(h, b, b.Capacity); return b.ToString(); }
    // The controls inside a window that a person can see, in the order Windows keeps them.
    public static IntPtr[] Controls(IntPtr parent) {
        List<IntPtr> found = new List<IntPtr>();
        EnumChildWindows(parent, delegate(IntPtr h, IntPtr l) { if (OutlookAI.Core.AddIn.NativeWindows.IsWindowVisible(h)) { found.Add(h); } return true; }, IntPtr.Zero);
        return found.ToArray();
    }
    public static void PointAt(IntPtr h) {
        OutlookAI.Core.AddIn.NativeWindows.RECT r;
        if (OutlookAI.Core.AddIn.NativeWindows.GetWindowRect(h, out r)) { Move((r.Left + r.Right) / 2, (r.Top + r.Bottom) / 2); System.Threading.Thread.Sleep(150); }
    }
    [DllImport("user32.dll")] static extern bool GetCursorPos(out OutlookAI.Core.AddIn.NativeWindows.POINT p);
    [DllImport("user32.dll")] static extern IntPtr WindowFromPoint(OutlookAI.Core.AddIn.NativeWindows.POINT p);
    [DllImport("user32.dll")] static extern IntPtr GetAncestor(IntPtr h, uint which);
    // Another program's window can lie over this one, and the click would answer that: seen on 2026-12-29 with two setups that
    // asked at once. So the window comes to the top first, for which a script needs the always-on-top of a moment.
    public static void ClickOn(IntPtr h) {
        PointAt(h);
        OutlookAI.Core.AddIn.NativeWindows.POINT p; IntPtr window = GetAncestor(h, 2);
        if (GetCursorPos(out p) && GetAncestor(WindowFromPoint(p), 2) != window) {
            foreach (int place in new int[] { -1, -2 }) { OutlookAI.Core.AddIn.NativeWindows.SetWindowPos(window, (IntPtr)place, 0, 0, 0, 0, 0x13); }
            System.Threading.Thread.Sleep(300);
        }
        Press();
    }
    [StructLayout(LayoutKind.Sequential)] struct GUITHREADINFO { public int Size, Flags; public IntPtr Active, Focus, Capture, MenuOwner, MoveSize, Caret; public OutlookAI.Core.AddIn.NativeWindows.RECT Rect; }
    [DllImport("user32.dll")] static extern bool GetGUIThreadInfo(uint thread, ref GUITHREADINFO info);
    // The control the next key goes to.
    public static IntPtr Focus() {
        GUITHREADINFO g = new GUITHREADINFO(); g.Size = Marshal.SizeOf(typeof(GUITHREADINFO));
        return GetGUIThreadInfo(0, ref g) ? g.Focus : IntPtr.Zero;
    }
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern IntPtr SendMessageTimeoutW(IntPtr h, uint m, IntPtr w, StringBuilder l, uint flags, uint ms, out IntPtr result);
    // What stands in an edit box: WM_GETTEXT to its program, 2 s at most.
    public static string TypedIn(IntPtr h) { StringBuilder b = new StringBuilder(4096); IntPtr r; SendMessageTimeoutW(h, 0x000D, (IntPtr)b.Capacity, b, 2, 2000, out r); return b.ToString(); }
    [DllImport("user32.dll")] static extern IntPtr GetParent(IntPtr h);
    [DllImport("user32.dll")] static extern bool GetClientRect(IntPtr h, out OutlookAI.Core.AddIn.NativeWindows.RECT r);
    // The pane that holds -inside, and every control in it a person can see: left, top, right, bottom, how far right it may
    // reach, whether it stands straight in the pane, its text. The pane's own size is without its scroll bar, which covers
    // whatever runs under it; a control may reach to the edge of what holds it.
    public static IntPtr PaneOf(IntPtr inside) { return GetParent(GetParent(inside)); }
    public static string[] Edges(IntPtr pane) {
        List<string> found = new List<string>(); OutlookAI.Core.AddIn.NativeWindows.RECT p, r, c;
        if (!OutlookAI.Core.AddIn.NativeWindows.GetWindowRect(pane, out p) || !GetClientRect(pane, out c)) { return new string[0]; }
        int right = p.Left + c.Right;
        found.Add(p.Left + "|" + p.Top + "|" + right + "|" + p.Bottom + "|" + p.Right + "|1|the pane");
        foreach (IntPtr h in Controls(pane)) {
            if (!OutlookAI.Core.AddIn.NativeWindows.GetWindowRect(h, out r)) { continue; }
            IntPtr up = GetParent(h); int limit = right; bool straight = up == pane;
            if (!straight && OutlookAI.Core.AddIn.NativeWindows.GetWindowRect(up, out p)) { limit = Math.Min(right, p.Right); }
            found.Add(r.Left + "|" + r.Top + "|" + r.Right + "|" + r.Bottom + "|" + limit + "|" + (straight ? 1 : 0) + "|" + TextOf(h));
        }
        return found.ToArray();
    }
    // A window as a person makes it smaller, no longer maximized, at the screen's left top; and where a control stands.
    [DllImport("user32.dll")] static extern bool MoveWindow(IntPtr h, int x, int y, int width, int height, bool paint);
    public static bool MakeSmall(IntPtr h, int width, int height) { OutlookAI.Core.AddIn.NativeWindows.ShowWindow(h, 9); return MoveWindow(h, 0, 0, width, height, true); }
    // How far a window is scrolled down: where it stands, how much of it shows, and where its end is, by its own scroll bar.
    [StructLayout(LayoutKind.Sequential)] struct SCROLLINFO { public int Size, Mask, Min, Max, Page, Pos, Track; }
    [DllImport("user32.dll")] static extern bool GetScrollInfo(IntPtr h, int bar, ref SCROLLINFO info);
    public static int[] ScrollOf(IntPtr h) { SCROLLINFO s = new SCROLLINFO(); s.Size = Marshal.SizeOf(typeof(SCROLLINFO)); s.Mask = 7; return GetScrollInfo(h, 1, ref s) ? new int[] { s.Pos, s.Page, s.Max } : new int[] { -1, 0, 0 }; }
    public static int[] Box(IntPtr h) { OutlookAI.Core.AddIn.NativeWindows.RECT r; OutlookAI.Core.AddIn.NativeWindows.GetWindowRect(h, out r); return new int[] { r.Left, r.Top, r.Right, r.Bottom }; }
    public static void Drag(int x, int y, int toX) {
        SetCursorPos(x, y); System.Threading.Thread.Sleep(400); mouse_event(2, 0, 0, 0, UIntPtr.Zero);
        for (int i = 1; i <= 20; i++) { System.Threading.Thread.Sleep(30); SetCursorPos(x + (toX - x) * i / 20, y); }
        System.Threading.Thread.Sleep(300); mouse_event(4, 0, 0, 0, UIntPtr.Zero);
    }
    // The wheel turned down over a point, as far as it goes.
    public static void WheelDown(int x, int y) { SetCursorPos(x, y); for (int i = 0; i < 15; i++) { System.Threading.Thread.Sleep(80); mouse_event(0x0800, 0, 0, unchecked((uint)-120), UIntPtr.Zero); } }
    [DllImport("oleacc.dll")] static extern int AccessibleObjectFromWindow(IntPtr h, uint part, ref Guid iid, [MarshalAs(UnmanagedType.IUnknown)] out object found);
    // Whether a check box the add-in draws itself is ticked, as it tells a screen reader: part -4 is the control's own area,
    // 0x10 the state "checked". UI Automation's .NET library had no such answer from it (2026-12-28).
    public static bool IsTicked(IntPtr h) {
        Guid iid = new Guid("618736E0-3C3D-11CF-810C-00AA00389B71"); object found;
        Marshal.ThrowExceptionForHR(AccessibleObjectFromWindow(h, 0xFFFFFFFC, ref iid, out found));
        return (Convert.ToInt32(((Accessibility.IAccessible)found).get_accState(0)) & 0x10) != 0;
    }
    public static void Close(IntPtr h) { PostMessage(h, 0x0010, IntPtr.Zero, IntPtr.Zero); }
    [DllImport("user32.dll")] static extern bool PostMessage(IntPtr h, uint m, IntPtr w, IntPtr l);
    public static int ProcessOf(IntPtr h) { uint p; OutlookAI.Core.AddIn.NativeWindows.GetWindowThreadProcessId(h, out p); return (int)p; }
}
'@
Add-Type -TypeDefinition ($pointerSource + "`n" + (Get-NativeWindowsSource)) -Language CSharp -ReferencedAssemblies 'Accessibility'
$Uia = [System.Windows.Automation.AutomationElement]
$Kind = [System.Windows.Automation.ControlType]

function Save-Picture([string] $Name) {
    $n = @(Get-ChildItem -LiteralPath $results -Filter '*.png' -ErrorAction SilentlyContinue).Count + 1
    $file = Join-Path $results ('{0:00}-{1}.png' -f $n, $Name)
    try { Save-ScreenPicture $file } catch { Note "no picture '$Name': $($_.Exception.Message)" }
    Note "picture $(Split-Path -Leaf $file)"
}

# What a person reads in a part of the screen, by the text recognition Windows has: a control's own text does not say that
# its last line is cut off. Three times as large, for Windows reads small letters badly.
function Read-Screen([int[]] $Box) {
    Add-Type -AssemblyName System.Runtime.WindowsRuntime
    [void][Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType = WindowsRuntime]
    [void][Windows.Graphics.Imaging.BitmapDecoder, Windows.Foundation, ContentType = WindowsRuntime]
    $asTask = @([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object { $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1' })[0]
    $get = { param($Operation, [Type] $Type) $t = $asTask.MakeGenericMethod($Type).Invoke($null, @($Operation)); [void]$t.Wait(30000); $t.Result }
    $w = $Box[2] - $Box[0]; $h = $Box[3] - $Box[1]
    if ($w -lt 1 -or $h -lt 1) { return '' }
    $small = New-Object System.Drawing.Bitmap($w, $h)
    $large = New-Object System.Drawing.Bitmap(($w * 3), ($h * 3))
    $file = New-Object System.IO.MemoryStream
    try {
        $g = [System.Drawing.Graphics]::FromImage($small); $g.CopyFromScreen($Box[0], $Box[1], 0, 0, $small.Size); $g.Dispose()
        $g = [System.Drawing.Graphics]::FromImage($large); $g.InterpolationMode = 'HighQualityBicubic'; $g.DrawImage($small, 0, 0, $w * 3, $h * 3); $g.Dispose()
        $large.Save($file, [System.Drawing.Imaging.ImageFormat]::Bmp); $file.Position = 0
        $decoder = & $get ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync([System.IO.WindowsRuntimeStreamExtensions]::AsRandomAccessStream($file))) ([Windows.Graphics.Imaging.BitmapDecoder])
        $picture = & $get ($decoder.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
        $read = & $get ([Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages().RecognizeAsync($picture)) ([Windows.Media.Ocr.OcrResult])
        return (@($read.Lines | ForEach-Object { $_.Text }) -join ' ')
    }
    finally { $small.Dispose(); $large.Dispose(); $file.Dispose() }
}

# THE WINDOWS a person can see, and the controls in them, by Windows' own list: UI Automation asks a window's
# program, and an Outlook that waits for an answer to VSTO's question kept it waiting for good (2026-12-28).
function Get-Windows {
    $list = @()
    foreach ($h in [OaiRehearsalDesk]::Visible()) {
        $name = ''
        try { $name = (Get-Process -Id ([OaiRehearsalDesk]::ProcessOf($h)) -ErrorAction Stop).ProcessName } catch { }
        $list += [pscustomobject]@{ Handle = $h; Process = $name; Class = [OutlookAI.Core.AddIn.NativeWindows]::ClassNameOf($h); Title = [OaiRehearsalDesk]::TextOf($h) }
    }
    return $list
}
function Find-Window([string] $Title) { return @(Get-Windows | Where-Object { $_.Title -eq $Title }) | Select-Object -First 1 }
function Get-ExplorerWindow { return @(Get-Windows | Where-Object { $_.Class -eq 'rctrl_renwnd32' -and $_.Title -notmatch ' - (Message|Rich Text|Plain Text|HTML)' }) | Select-Object -First 1 }
function Get-ComposeWindow { return @(Get-Windows | Where-Object { $_.Class -eq 'rctrl_renwnd32' -and $_.Title -match ' - Message ' }) | Select-Object -First 1 }

# The control in a window that says exactly -Text (an underlined letter's & left out) or is of -Class, or $null.
function Find-Control($Window, [string] $Text, [string] $Class) {
    foreach ($h in [OaiRehearsalDesk]::Controls($Window.Handle)) {
        if ($Text -and [OaiRehearsalDesk]::TextOf($h).Replace('&', '') -ne $Text) { continue }
        if ($Class -and [OutlookAI.Core.AddIn.NativeWindows]::ClassNameOf($h) -notlike $Class) { continue }
        return $h
    }
    return $null
}
# Every text of a window's controls that a person can read.
function Get-Texts($Window) { return @([OaiRehearsalDesk]::Controls($Window.Handle) | ForEach-Object { [OaiRehearsalDesk]::TextOf($_) } | Where-Object { $_ }) }
function Get-VersionLine($Window) { return @(Get-Texts $Window | Where-Object { $_ -match '^v\d+\.\d+\.\d+' }) | Select-Object -First 1 }

# One page of OutlookAI Settings, known by a text that stands on it: its tabs are drawn by the add-in, so they are turned
# with the keys a tab strip answers to, Ctrl+Tab. True when the page is there.
function Select-SettingsPage($Window, [string] $TextOnIt, [switch] $Tab) {
    for ($i = 0; $i -lt 8; $i++) {
        # -Tab: by the page's own name, which Windows holds as the text of the page's window.
        if ($Tab) { if (@([OaiRehearsalDesk]::Controls($Window.Handle) | Where-Object { [OaiRehearsalDesk]::TextOf($_) -ceq $TextOnIt }).Count -gt 0) { return $true } }
        elseif (@(Get-Texts $Window) -contains $TextOnIt) { return $true }
        [System.Windows.Forms.SendKeys]::SendWait('^{TAB}')
        Start-Sleep -Milliseconds 700
    }
    return $false
}

# Clicks in the pane's instruction box until the cursor is there, five times at most, once Outlook has put it somewhere: where
# it stood before, and 0.2 and 1.5 s after each click.
function Set-CursorInBox($Box, [switch] $Quick) {
    if (-not $Quick) { [void](Wait-Until 15 { [OaiRehearsalDesk]::Focus() -ne [IntPtr]::Zero }); Start-Sleep -Seconds 3 }
    $clicks = 0
    $trail = @([OutlookAI.Core.AddIn.NativeWindows]::ClassNameOf([OaiRehearsalDesk]::Focus()))
    while ($clicks -lt 5 -and [OaiRehearsalDesk]::Focus() -ne $Box) {
        $clicks++
        [OaiRehearsalDesk]::ClickOn($Box)
        foreach ($ms in @(200, 1300)) { Start-Sleep -Milliseconds $ms; $trail += [OutlookAI.Core.AddIn.NativeWindows]::ClassNameOf([OaiRehearsalDesk]::Focus()) }
    }
    return [pscustomobject]@{ There = ([OaiRehearsalDesk]::Focus() -eq $Box); Text = "$clicks click(s); the cursor before, 0.2 s and 1.5 s after each: $($trail -join ', ')" }
}

# How the pane's parts stand in it: Cut is what runs over the edge of what holds it, Uneven a frame with another room at its
# right than at its left, Under the last button where the version line covers it, Bar whether it scrolls, Text every edge.
function Get-PaneEdges($Mail) {
    $draft = Find-Control $Mail 'Draft new email'
    if (-not $draft) { return $null }
    $parts = @([OaiRehearsalDesk]::Edges([OaiRehearsalDesk]::PaneOf($draft)) | ForEach-Object { $x = $_ -split '\|', 7; [pscustomobject]@{ Left = [int]$x[0]; Top = [int]$x[1]; Right = [int]$x[2]; Bottom = [int]$x[3]; Limit = [int]$x[4]; Straight = ($x[5] -eq '1'); Name = $x[6] } })
    $pane = $parts[0]
    $rest = @($parts | Select-Object -Skip 1)
    $cut = @($rest | Where-Object { $_.Right -gt $_.Limit } | ForEach-Object { "'$($_.Name)' by $($_.Right - $_.Limit)" })
    $uneven = @($rest | Where-Object { $_.Straight -and $_.Name -match '^(Quick Actions|Instruction)' -and [math]::Abs(($_.Left - $pane.Left) - ($pane.Right - $_.Right)) -gt 2 } | ForEach-Object { "'$($_.Name)' has $($_.Left - $pane.Left) left and $($pane.Right - $_.Right) right" })
    $last = @($rest | Where-Object { $_.Name -eq 'Edit selection only' }) | Select-Object -First 1
    $line = @($rest | Where-Object { $_.Name -match '^v\d+\.\d+' }) | Select-Object -First 1
    $under = ''
    if ($last -and $line -and $last.Bottom -gt $line.Top -and $last.Top -lt $line.Bottom) { $under = "'$($last.Name)' reaches $($last.Bottom), the version line starts at $($line.Top)" }
    $text = "pane $($pane.Right - $pane.Left) wide$(if ($pane.Limit -gt $pane.Right) { " beside a scroll bar of $($pane.Limit - $pane.Right)" }); " + (@($rest | Where-Object { $_.Name } | ForEach-Object { "$($_.Name) $($_.Left)-$($_.Right)" }) -join ', ')
    return [pscustomobject]@{ Ok = ($cut.Count -eq 0 -and $uneven.Count -eq 0); Bar = ($pane.Limit -gt $pane.Right); Under = $under; Pane = $pane; Text = "cut off: $($cut -join ', '); uneven: $($uneven -join ', '); $text" }
}
function Add-PaneCheck($Mail, [string] $When) {
    $e = Get-PaneEdges $Mail
    if (-not $e) { Add-Check "the pane is there $When" $false 'no pane'; return $null }
    Add-Check "the pane's frames and buttons stand inside it, with as much room right as left, $When" $e.Ok $e.Text
    return $e
}

# The pane asked without a Claude Code that can answer: what it says then has to stand there whole, to its last words, as far as
# a person can read it. -Scroll turns the wheel first, in a pane that is too low for all of it.
function Get-PaneError($Mail) { return @([OaiRehearsalDesk]::Controls($Mail.Handle) | Where-Object { [OaiRehearsalDesk]::TextOf($_) -match $PaneErrors }) | Select-Object -First 1 }
function Invoke-PaneError($Mail) {
    [void](Set-CursorInBox (Find-Control $Mail '' 'WindowsForms10.EDIT*'))
    [System.Windows.Forms.SendKeys]::SendWait($Instruction)
    [OaiRehearsalDesk]::ClickOn((Find-Control $Mail 'Draft new email'))
    Move-PointerAway
    return [bool](Wait-Until 120 { -not (Find-Control $Mail 'Stop') -and (Get-PaneError $Mail) })
}
function Add-ErrorCheck($Mail, [string] $When, [switch] $Scroll) {
    $label = Get-PaneError $Mail
    if (-not $label) { Add-Check "the pane says what is wrong $When" $false (@(Get-Texts $Mail) -join ' | '); return }
    $e = Get-PaneEdges $Mail
    if ($Scroll) {
        # To the end: until the scroll bar stays where it is. Over the pane's own margin, for the instruction box keeps a wheel
        # turned over it to itself (2026-12-28).
        $pane = [OaiRehearsalDesk]::PaneOf((Find-Control $Mail 'Draft new email'))
        $trail = @([OaiRehearsalDesk]::ScrollOf($pane)[0])
        do {
            [OaiRehearsalDesk]::WheelDown(($e.Pane.Left + 4), [int](($e.Pane.Top + $e.Pane.Bottom) / 2))
            Start-Sleep -Seconds 1
            $trail += [OaiRehearsalDesk]::ScrollOf($pane)[0]
        } while ($trail[-1] -ne $trail[-2] -and $trail.Count -lt 12)
        Move-PointerAway
        Start-Sleep -Seconds 1
        $bar = [OaiRehearsalDesk]::ScrollOf($pane)
        Add-Check "the pane scrolls to its end, $When" ($bar[0] -ge 0 -and $bar[0] + $bar[1] -ge $bar[2]) "stood at $($trail -join ', '); shows $($bar[1]) of $($bar[2])"
        $low = @([OaiRehearsalDesk]::Edges($pane) | Select-Object -Skip 1 | ForEach-Object { $x = $_ -split '\|', 7; if ([int]$x[3] -gt $e.Pane.Bottom) { "'$($x[6])' ends at $($x[3])" } })
        Add-Check "and nothing of it stays below that end, $When" ($low.Count -eq 0) "the pane ends at $($e.Pane.Bottom); below it: $($low -join ', ')"
    }
    $box = [OaiRehearsalDesk]::Box($label)
    $seen = @([math]::Max($box[0], $e.Pane.Left), [math]::Max($box[1], $e.Pane.Top), [math]::Min($box[2], $e.Pane.Right), [math]::Min($box[3], $e.Pane.Bottom))
    $read = Read-Screen $seen
    $text = [OaiRehearsalDesk]::TextOf($label)
    Add-Check "the pane's error stands there to its last words, $When" (Test-ErrorIsWhole $text $read) "on screen: '$read'; its text ends: '$(($text -split "\n")[-1])'; the line is $($box[2] - $box[0]) x $($box[3] - $box[1])"
}

# OutlookAI Settings' switches for the AI apps, and whether its AI apps tab is done asking RegisterAI: its line then says
# when the apps were last checked.
function Get-AppSwitches($Window) {
    $list = @()
    foreach ($h in [OaiRehearsalDesk]::Controls($Window.Handle)) {
        $text = [OaiRehearsalDesk]::TextOf($h)
        if ($text -notlike 'Keep OutlookAI registered in *') { continue }
        $list += [pscustomobject]@{ Handle = $h; Text = $text; On = [OaiRehearsalDesk]::IsTicked($h) }
    }
    return $list
}
function Test-AppsSettled($Window) { return [bool](@(Get-Texts $Window) | Where-Object { $_ -like 'Last checked *' }) }

function Move-PointerAway { [OaiRehearsalDesk]::Move(0, 32767) }
function Wait-Until([int] $Seconds, [scriptblock] $Test) {
    $clock = [System.Diagnostics.Stopwatch]::StartNew()
    while ($clock.Elapsed.TotalSeconds -lt $Seconds) {
        $r = & $Test
        if ($r) { return $r }
        Start-Sleep -Milliseconds 500
    }
    return $null
}

# Outlook as a person starts it: a shortcut handed to the running shell, so its parent and its token are Explorer's.
# Windows that come up are named, the VSTO question is answered with Install where -AnswerTrust says so.
# Returns the seconds to Outlook's window and every window that asked something.
# -TimeLoad: when Outlook had Office's loader for add-ins like this one, just after it read whether to load it: to a quarter
# of a second or so. Get-AddInStart then says when OutlookAI had started in it.
function Start-OutlookAsAPerson([switch] $AnswerTrust, [switch] $Quick, [int] $Seconds = 420, [switch] $TimeLoad) {
    $lnk = Join-Path $state 'Outlook.lnk'
    $shell = New-Object -ComObject WScript.Shell
    $s = $shell.CreateShortcut($lnk); $s.TargetPath = $OutlookExe; $s.Arguments = "/profile `"$($config.profile)`""; $s.Save()
    $clock = [System.Diagnostics.Stopwatch]::StartNew()
    Start-Process -FilePath explorer.exe -ArgumentList "`"$lnk`""
    $asked = @()
    $window = $null
    $quietSince = $null
    $script:loadBegun = $null
    $script:flashes = @()
    while ($clock.Elapsed.TotalSeconds -lt $Seconds) {
        if ($TimeLoad -and $null -eq $script:loadBegun) {
            if (@(Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue | ForEach-Object { $_.Modules } | Where-Object { $_.FileName -like '*\VSTOLoader.dll' }).Count -gt 0) { $script:loadBegun = [datetime]::UtcNow }
        }
        $all = @(Get-Windows)
        # A window of a program the add-in starts beside Outlook: a person should never see one.
        foreach ($w in @($all | Where-Object { $_.Process -match '^(OutlookAI\.|RegisterAI|claude|codex|node|cmd|conhost|reg|certutil)' })) { $t = "$($w.Process) '$($w.Title)'"; if ($script:flashes -notcontains $t) { $script:flashes += $t; Save-Picture 'another-window' } }
        $prompt = @($all | Where-Object { $_.Title -eq $TrustPromptTitle }) | Select-Object -First 1
        if ($prompt) {
            $quietSince = $null
            if ($asked -notcontains $TrustPromptTitle) {
                $asked += $TrustPromptTitle
                Start-Sleep -Seconds 1
                Save-Picture 'trust-question'
                $script:facts.trustQuestion = @(Get-Texts $prompt)
            }
            if (-not $AnswerTrust) { break }
            $b = Find-Control $prompt 'Install'
            if ($b) { [OaiRehearsalDesk]::ClickOn($b); Note 'answered the trust question with Install' }
            Start-Sleep -Seconds 2
            continue
        }
        $e = Get-ExplorerWindow
        if ($e) {
            if (-not $window) { $window = $e; Note "Outlook's window after $([int]$clock.Elapsed.TotalSeconds) s: $($e.Title)" }
            if ($null -eq $quietSince) { $quietSince = $clock.Elapsed.TotalSeconds }
            if ($Quick -or $clock.Elapsed.TotalSeconds - $quietSince -gt 15) { break }
        }
        Start-Sleep -Milliseconds 150
    }
    foreach ($w in @(Get-Windows | Where-Object { $_.Process -eq 'OUTLOOK' -and $_.Class -ne 'rctrl_renwnd32' -and $_.Title })) { $asked += "$($w.Class) '$($w.Title)'" }
    return [pscustomobject]@{ Window = $window; Asked = @($asked); Seconds = [math]::Round($clock.Elapsed.TotalSeconds, 1) }
}

# When OutlookAI had started in the Outlook that runs now, by its own stamp; $null when it is not in there. Its files say
# nothing: Outlook runs copies of them, which Office's runtime makes elsewhere, and Windows does not list those among the
# modules of the process.
function Get-AddInStart {
    $p = Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue | Select-Object -First 1
    $s = Get-ItemProperty -LiteralPath "$AppKey\AddIn" -ErrorAction SilentlyContinue
    if (-not $p -or -not $s -or $s.StartupProcessId -ne $p.Id) { return $null }
    $at = [datetime]::Parse($s.StartupCompleteUtc, [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::RoundtripKind)
    if ($at -lt $p.StartTime.ToUniversalTime()) { return $null }
    return $at
}
# How long the start before this one, with -TimeLoad, took from Office's loader to that stamp; $null when either is not there.
function Get-LoadSeconds {
    $done = Get-AddInStart
    if (-not $done -or -not $script:loadBegun) { return $null }
    return [math]::Round(($done - $script:loadBegun).TotalSeconds, 2)
}

# The X of Outlook's window, and how long its process then lives.
function Close-OutlookAsAPerson([int] $Seconds = 180) {
    $e = Get-ExplorerWindow
    if (-not $e) { return [pscustomobject]@{ Closed = $false; Seconds = 0; Left = 'no window of Outlook''s to close' } }
    $pids = @(Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
    $clock = [System.Diagnostics.Stopwatch]::StartNew()
    [OaiRehearsalDesk]::Close($e.Handle)
    $gone = Wait-Until $Seconds { @(Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue | Where-Object { $pids -contains $_.Id }).Count -eq 0 }
    $left = ''
    if (-not $gone) {
        Save-Picture 'outlook-still-runs'
        $left = "still running; its windows: " + ((@(Get-Windows | Where-Object { $_.Process -eq 'OUTLOOK' } | ForEach-Object { "$($_.Class) '$($_.Title)'" })) -join ', ')
    }
    return [pscustomobject]@{ Closed = [bool]$gone; Seconds = [math]::Round($clock.Elapsed.TotalSeconds, 1); Left = $left }
}

# A new mail as a person opens one, with the pane beside it: the window, and the pane's version line.
function Open-NewMail([switch] $Quick) {
    Start-Process -FilePath $OutlookExe -ArgumentList '/c', 'ipm.note'
    $w = Wait-Until 90 { Get-ComposeWindow }
    if (-not $w) { return $null }
    [void][OutlookAI.Core.AddIn.NativeWindows]::ShowWindow($w.Handle, 3)
    [void](Wait-Until 60 { Find-Control $w 'Draft new email' })
    if (-not $Quick) { Start-Sleep -Seconds 2 }
    # In front, as for a person: Windows does not let a program that nobody clicked in put its window there, so its title
    # bar is clicked.
    $r = New-Object OutlookAI.Core.AddIn.NativeWindows+RECT
    if ([OutlookAI.Core.AddIn.NativeWindows]::GetWindowRect($w.Handle, [ref]$r)) { [OaiRehearsalDesk]::Click([int]($r.Left + ($r.Right - $r.Left) * 0.6), $r.Top + 20); Start-Sleep -Milliseconds 500 }
    return $w
}
function Close-WithoutSaving($Window) {
    [OaiRehearsalDesk]::Close($Window.Handle)
    $d = Wait-Until 6 { Find-Window 'Microsoft Outlook' }
    if ($d) { $no = Find-Control $d 'No'; if ($no) { [OaiRehearsalDesk]::ClickOn($no) } }
    [void](Wait-Until 15 { -not (Get-ComposeWindow) })
}

# An installer as a person runs it: double-clicked, Install clicked on its one page.
function Invoke-SetupAsAPerson([string] $Path, [string] $Picture) {
    $p = Start-Process -FilePath $Path -PassThru
    $clock = [System.Diagnostics.Stopwatch]::StartNew()
    $seen = @()
    $said = ''
    while (-not $p.HasExited -and $clock.Elapsed.TotalSeconds -lt 420) {
        foreach ($w in @(Get-Windows | Where-Object { $_.Process -like 'OutlookAI-*' })) {
            if ($seen -notcontains $w.Title) { $seen += $w.Title; Save-Picture $Picture }
            $b = Find-Control $w 'Install'
            if ($b) { $said = (@(Get-Texts $w) -join ' | ') -replace '\s+', ' '; [OaiRehearsalDesk]::ClickOn($b); Move-PointerAway; Start-Sleep -Seconds 1 }
        }
        Start-Sleep -Milliseconds 700
    }
    $done = $p.HasExited
    return [pscustomobject]@{ Ok = ($done -and $p.ExitCode -eq 0); Windows = $seen; Said = $said; Text = "ended $done, exit $(if ($done) { $p.ExitCode }), $([int]$clock.Elapsed.TotalSeconds) s, windows: $($seen -join ', ')" }
}

# What a person sets, written where OutlookAI Settings writes it, with Outlook closed.
function Set-PersonsChoices {
    New-Item -Path "$AppKey\Prompts\Sections" -Force | Out-Null
    New-ItemProperty -LiteralPath "$AppKey\Prompts\Sections" -Name 'Preamble' -PropertyType String -Value $PromptText -Force | Out-Null
    New-ItemProperty -LiteralPath $AppKey -Name 'RehearsalMark' -PropertyType String -Value 'kept' -Force | Out-Null
    if (Test-Path -LiteralPath "$AppKey\Tuning") { New-ItemProperty -LiteralPath "$AppKey\Tuning" -Name 'OstEnabled' -PropertyType DWord -Value 0 -Force | Out-Null }
}
# Whether they are what OutlookAI Settings shows: the prompt in its box, the switch off, the value there.
function Test-PersonsChoices($Settings) {
    $boxes = @()
    if (Select-SettingsPage $Settings 'Prompts' -Tab) { $boxes = @([OaiRehearsalDesk]::Controls($Settings.Handle) | Where-Object { [OutlookAI.Core.AddIn.NativeWindows]::ClassNameOf($_) -like 'WindowsForms10.EDIT*' } | ForEach-Object { [OaiRehearsalDesk]::TypedIn($_) }) }
    $ost = (Get-ItemProperty -LiteralPath "$AppKey\Tuning" -ErrorAction SilentlyContinue).OstEnabled
    $mark = (Get-ItemProperty -LiteralPath $AppKey -ErrorAction SilentlyContinue).RehearsalMark
    return [pscustomobject]@{ Ok = ($boxes -ccontains $PromptText -and $ost -eq 0 -and $mark -eq 'kept'); Text = "the prompt on its page: $($boxes -ccontains $PromptText); the switch for bigger data files: $ost; the value: $mark" }
}

# OutlookAI Settings from the ribbon's button, or $null. The ribbon's buttons are no windows, so UI Automation reads them.
function Open-Settings {
    $w = Get-ExplorerWindow
    if (-not $w) { return $null }
    [void][OutlookAI.Core.AddIn.NativeWindows]::ShowWindow($w.Handle, 3)
    Start-Sleep -Seconds 2
    $outlook = $Uia::FromHandle($w.Handle)
    $button = Wait-Until 60 { $g = Find-Named $outlook $Kind::Group 'OutlookAI'; if ($g) { Find-Named $g $Kind::Button 'Settings' } }
    if (-not $button) { return $null }
    $r = $button.Current.BoundingRectangle
    [OaiRehearsalDesk]::Click([int]($r.X + $r.Width / 2), [int]($r.Y + $r.Height / 2))
    $s = Wait-Until 30 { Find-Window 'OutlookAI Settings' }
    Start-Sleep -Seconds 2
    Move-PointerAway
    return $s
}

# What the installed mail server answers an agent that asks outlook_health; or, when it does not start, what it said.
# outlook_health waits for nothing: until an Outlook that has just been opened is 20 s old, it says that Outlook is still
# starting, and does not connect. So it is asked again until that is over.
function Get-ServerHealth([string] $Label) {
    . (Join-Path $PSScriptRoot 'McpStdioClient.ps1')
    $server = $null
    try {
        $server = Start-McpStdioServer -ServerExe $ServerExe -ClientName 'release-rehearsal' -TimeoutSeconds 120
        $deadline = (Get-Date).AddSeconds(60)
        while ($true) {
            $reply = Invoke-McpToolCall -Session $server -Tool 'outlook_health'
            $text = [string]@($reply.result.content)[0].text
            [System.IO.File]::WriteAllText((Join-Path $results "$Label-outlook-health.json"), $text)
            $health = $text | ConvertFrom-Json
            if ($health.outlook.start.state -ne 'settling' -or (Get-Date) -ge $deadline) { break }
            Start-Sleep -Seconds 2
        }
        $ok = (-not $reply.result.isError -and $health.outlook.comConnected -and $health.registration.runningFrom -eq $ServerExe)
        $apps = @($health.registration.registerAi.clients | Where-Object { $_ } | ForEach-Object { "$($_.client) $($_.state)" })
        return [pscustomobject]@{ Ok = $ok; Text = "outlook_health, $($text.Length) characters: connected $($health.outlook.comConnected), running from $($health.registration.runningFrom), entries in the AI apps: $(if ($apps) { $apps -join ', ' } else { 'not read yet' })" }
    }
    catch {
        $said = @(Invoke-NativeCommand { '' | & $ServerExe 2>&1 }) -join ' '
        [System.IO.File]::WriteAllText((Join-Path $results "$Label-server-says.txt"), "$($_.Exception.Message)`r`n$said`r`nexit $LASTEXITCODE")
        return [pscustomobject]@{ Ok = $false; Text = "it does not start: $($_.Exception.Message); run by hand it says '$said', exit $LASTEXITCODE" }
    }
    finally { if ($server) { [void](Stop-McpStdioServer -Session $server -KillIfStillRunning) } }
}

# Every file of the installed OutlookAI by its path in its folder, also into the results.
function Get-SetupFiles([string] $Label) {
    $list = @(Get-ChildItem -LiteralPath $SetupDir -Recurse -File -Force -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName.Substring($SetupDir.Length + 1) } | Sort-Object)
    if ($Label) { [System.IO.File]::WriteAllLines((Join-Path $results "files-$Label.txt"), $list) }
    return $list
}

# The installed programs with their sizes and times, to tell whether a run touched any, and what setup keeps beside them
# while it is at work: the version before, and the copy that a refused update left.
function Get-ProgramLines {
    return @(Get-ChildItem -LiteralPath $SetupDir -Recurse -File -Force -ErrorAction SilentlyContinue | ForEach-Object { "$($_.FullName.Substring($SetupDir.Length + 1))|$($_.Length)|$($_.LastWriteTimeUtc.Ticks)" } | Sort-Object)
}
function Get-WhatIsBeside { return @(Get-ChildItem -LiteralPath (Split-Path -Parent $SetupDir) -Force -ErrorAction SilentlyContinue | Where-Object { $_.Name -like 'Setup.*' } | ForEach-Object { $_.Name }) }
function Get-AtNextSignIn([string] $Name) { return [string](Get-ItemProperty -LiteralPath $AtNextSignIn -ErrorAction SilentlyContinue).$Name }
# -Refused: the update that was refused leaves its installer, for the next one.
function Add-UntouchedCheck([string] $What, [string[]] $Before, [string] $Version, [switch] $Refused) {
    $now = @(Get-ProgramLines)
    $d = @(Compare-Object $Before $now | ForEach-Object { "$($_.SideIndicator) $($_.InputObject)" })
    $s = Get-InstalledState
    $beside = @(Get-WhatIsBeside)
    $wanted = @()
    if ($Refused) { $wanted = @($SetupCopy) }
    Add-Check $What ($Before.Count -gt 0 -and $d.Count -eq 0 -and ($beside -join ',') -eq ($wanted -join ',') -and $s.version -eq $Version -and $s.loadBehavior -eq 3 -and $s.files['McpServer\OutlookAI.McpServer.exe']) "$($Before.Count) file(s) before, $($now.Count) after, different: $($d.Count) $(@($d | Select-Object -First 5) -join ', '); beside them: $($beside -join ', '); registered $($s.version), LoadBehavior $($s.loadBehavior)"
}

# A question of a program's: waits for a window of its that has a button -Having, takes a picture and what it says, and
# clicks -Click there. $null when none comes, and when a message box is still there ten seconds after the click. -Saying:
# only a window with these words in it.
function Invoke-Answer([string] $Of, [string] $Having, [string] $Click, [string] $Picture, [int] $Seconds = 60, [string] $Saying = '') {
    $w = Wait-Until $Seconds { @(Get-Windows | Where-Object { $_.Process -match $Of } | Where-Object { (Find-Control $_ $Having) -and ((Get-Texts $_) -join ' ') -match $Saying }) | Select-Object -First 1 }
    if (-not $w) { Save-Picture "no-$Picture"; return $null }
    Start-Sleep -Milliseconds 500
    Save-Picture $Picture
    $said = (@(Get-Texts $w) -join ' | ') -replace '\s+', ' '
    $b = Find-Control $w $Click
    [OaiRehearsalDesk]::ClickOn($b)
    Move-PointerAway
    Start-Sleep -Seconds 1
    if ($w.Class -eq '#32770' -and -not (Wait-Until 10 { -not [OutlookAI.Core.AddIn.NativeWindows]::IsWindowVisible($b) })) {
        $front = [OaiRehearsalDesk]::Front()
        Save-Picture "a-click-that-did-nothing"
        Note "the click on '$Click' did nothing: '$said' is still there; in front: $([OutlookAI.Core.AddIn.NativeWindows]::ClassNameOf($front)) '$([OaiRehearsalDesk]::TextOf($front))' of $((Get-Process -Id ([OaiRehearsalDesk]::ProcessOf($front)) -ErrorAction SilentlyContinue).ProcessName)"
        return $null
    }
    return $said
}

# The candidate's own setup by hand, up to the moment it has set the installed version aside and writes its own files, which
# takes it about 0.6 s: so the pointer waits on its Cancel button.
function Start-SetupUntilItWrites {
    $p = Start-Process -FilePath (Join-Path $Dir $config.candidateFile) -PassThru
    $w = Wait-Until 120 { @(Get-Windows | Where-Object { $_.Process -match $SetupProgram } | Where-Object { Find-Control $_ 'Install' }) | Select-Object -First 1 }
    $cancel = Find-Control $w 'Cancel'
    [OaiRehearsalDesk]::ClickOn((Find-Control $w 'Install'))
    $clock = [System.Diagnostics.Stopwatch]::StartNew()
    [OaiRehearsalDesk]::PointAt($cancel)
    while (-not (Test-Path -LiteralPath "$SetupDir.previous") -and $clock.Elapsed.TotalSeconds -lt 120) { [System.Threading.Thread]::Sleep(5) }
    return [pscustomobject]@{ Process = $p; Writes = (Test-Path -LiteralPath "$SetupDir.previous") }
}

# The updater's own setup from its start to its end, with every window it shows.
function Watch-Update {
    $clock = [System.Diagnostics.Stopwatch]::StartNew()
    $started = Wait-Until 60 { @(Get-SetupProcesses).Count -gt 0 }
    $after = [math]::Round($clock.Elapsed.TotalSeconds, 1)
    $titles = @()
    $pictures = 0
    $quiet = 0
    while ($started -and $clock.Elapsed.TotalSeconds -lt 420 -and $quiet -lt 6) {
        if (@(Get-SetupProcesses).Count -eq 0) { $quiet++ } else { $quiet = 0 }
        foreach ($w in @(Get-Windows | Where-Object { $_.Process -like 'OutlookAI-*' })) {
            $text = "$($w.Class) '$($w.Title)'"
            if ($titles -notcontains $text) { $titles += $text }
            if ($pictures -lt 4) { $pictures++; Save-Picture 'update-installs' }
        }
        Start-Sleep -Milliseconds 500
    }
    return [pscustomobject]@{ Started = [bool]$started; After = $after; Ended = ($started -and $quiet -ge 6); Seconds = [math]::Round($clock.Elapsed.TotalSeconds - 3, 1); Windows = $titles }
}

# The uninstaller's own processes: it copies itself to the temp folder and goes on from there, so its entry in Windows'
# list is gone before it is done.
function Get-UninstallProcesses { return @(Get-Process -ErrorAction SilentlyContinue | Where-Object { $_.ProcessName -match '^(_unins|_iu|unins0)' }) }
function Start-Uninstall([string] $Label, [switch] $ByHand) {
    $said = @("/LOG=`"$(Join-Path $results "uninstall-$Label.log")`"")
    if (-not $ByHand) { $said += '/VERYSILENT', '/NORESTART', '/SUPPRESSMSGBOXES' }
    return Start-Process -FilePath (Join-Path $SetupDir 'unins000.exe') -ArgumentList $said -PassThru
}
# What of the settings a run took or changed, without what setup and the AI apps' passes keep for themselves.
function Get-SettingsLost([string[]] $Before, [string[]] $After) { return @((Compare-Lines $Before $After).Lost | Where-Object { $_ -notmatch '^\S+\\OutlookAI\\(InstallDir|Mcp\\Clients\\)' }) }

# A mail server as an AI app that runs as administrator has it, which setup may not stop. Its process, or $null.
function Start-AdminServer {
    [System.IO.File]::WriteAllText($AdminServerFlag, '')
    $script:adminTask = @(Invoke-NativeCommand { & schtasks.exe /run /tn $AdminServerTask 2>&1 }) -join ' '
    $server = Wait-Until 60 { @(Get-Process -Name 'OutlookAI.McpServer' -ErrorAction SilentlyContinue) | Select-Object -First 1 }
    Start-Sleep -Seconds 3
    return $server
}
function Stop-AdminServer {
    Remove-Item -LiteralPath $AdminServerFlag
    return Wait-Until 30 { @(Get-Process -Name 'OutlookAI.McpServer' -ErrorAction SilentlyContinue).Count -eq 0 }
}

# What an update left: the version, the runtime, the settings, the AI apps.
function Test-AfterUpdate {
    $now = Get-InstalledState
    $script:facts.installed = $now
    Add-Check "OutlookAI $($config.candidateVersion) is installed" ($now.version -eq $config.candidateVersion -and $now.files['OutlookAI.dll'] -eq $config.candidateVersion -and $now.files['McpServer\OutlookAI.McpServer.exe'] -eq $config.candidateVersion) "registered $($now.version); $((@($now.files.Keys | ForEach-Object { "$_ $($now.files[$_])" })) -join ', ')"
    $files = @(Get-SetupFiles 'updated')
    $versions = @($files | Where-Object { $_ -match '^Application Files\\([^\\]+)' } | ForEach-Object { $Matches[1] } | Select-Object -Unique)
    Add-Check 'no program files of the released version are left' ($versions.Count -eq 1) "under Application Files: $($versions -join ', ')"
    $beside = @(Get-WhatIsBeside)
    Add-Check 'and no second copy of the programs' ($beside.Count -eq 0) "beside the Setup folder: $($beside -join ', ')"
    $script:facts.filesOnlyReleasedHad = @([System.IO.File]::ReadAllLines((Join-Path $results 'files-released.txt')) | Where-Object { $_ -notin $files })
    # One poll of the new version's can fall in the stalled update; what it writes is its own.
    $before = @([System.IO.File]::ReadAllLines((Join-Path $state 'settings-before.txt')))
    $set = @(Get-SettingLines $AppKey)
    $d = Compare-Lines $before $set
    $lost = @($d.Lost | Where-Object { $_ -notmatch $OldNotes })
    Add-Check 'what the released version noted about its registration is gone' (@($set | Where-Object { $_ -match $OldNotes }).Count -eq 0) "$(@($before | Where-Object { $_ -match $OldNotes }).Count) before"
    if ($Phase -ne 'Update') { $lost = @($lost | Where-Object { $_ -match $Choices }) }
    $script:facts.settings = [ordered]@{ lost = $lost; new = $d.New }
    Add-Check 'the update changed none of the settings that were there' ($lost.Count -eq 0) "$($before.Count) value(s) before; lost or changed: $($lost.Count) $($lost -join '; '); new: $($d.New -join ', ')"
    Add-Check 'VSTO''s trust entry is still there' ($now.trustEntries -eq 1) "$($now.trustEntries)"
    $runtimes = @($now.privateRuntimes) -join ', '
    if ($config.runtime -eq 'served') { Add-Check 'the mail server''s own .NET runtime is in place' (@($now.privateRuntimes) -contains $config.runtimeVersion) $runtimes }
    else { Add-Check 'and the runtime is not in place, which this run is about' (@($now.privateRuntimes).Count -eq 0) $runtimes }
    if ($config.aiApps) {
        $e = Get-AppEntries 'updated'
        $script:facts.aiApps = $e
        if ($config.runtime -eq 'served') {
            $on = $config.claudeCode -eq 'on'
            Add-Check "Claude Code $(if ($on) { 'has the new version''s entry, by its full path, and its rule' } else { 'is left alone, as the person had told the released version' })" (Test-ClaudeEntry $e.Claude $on) $e.Text
            Add-Check 'Codex has the new version''s entry, and runs its tools without asking' ($e.Codex.command -eq $ServerExe -and $e.Codex.approval -eq 'approve') $e.Text
            Add-OldCopyCheck $on
        }
        else {
            # Nothing is written while the server could not start: the start that gets the runtime writes the entries.
            $was = ''
            if ($config.claudeCode -eq 'on') { $was = $ReleasedClaudeCommand }
            Add-Check 'the AI apps'' entries are as they were, while the server could not start' ($e.Claude.command -eq $was -and $e.Codex.command -eq '') $e.Text
            Add-OldCopyCheck $false
        }
        Add-Check 'the other server and the person''s own rule are as they were' $e.Others "$($e.Others)"
    }
    $f = Join-Path $env:LOCALAPPDATA 'OutlookAI\dotnet-setup.log'
    if (Test-Path -LiteralPath $f) {
        Copy-Item -LiteralPath $f -Destination $results -Force
        if ($config.runtime -ne 'served') { Note "the runtime's log: $(@([System.IO.File]::ReadAllLines((Join-Path $results 'dotnet-setup.log')) | Select-Object -Last 2) -join ' | ')" }
    }
    $folders = @(Get-ChildItem -LiteralPath (Join-Path $env:LOCALAPPDATA 'OutlookAI') -Directory -Filter 'dotnet.setup-*' -ErrorAction SilentlyContinue | ForEach-Object { $_.Name })
    Add-Check 'the download leaves nothing half-done behind' ($folders.Count -eq 0) ($folders -join ', ')
    $script:facts.leftInTemp = @(Get-ChildItem -Path (Join-Path $env:TEMP 'OutlookAI-*.exe') -ErrorAction SilentlyContinue | ForEach-Object { "$($_.Name) $($_.Length)" })
}

# The uninstaller from beginning to end, on a PC where a person set something and used the tools: what stays, what goes.
function Test-Uninstall([string] $Label, [switch] $FromReleased) {
    $own = Join-Path $env:LOCALAPPDATA 'OutlookAI'
    # A backup of a signature and a saved attachment, as the mail server leaves them; its audit log is there once it ran. And
    # a run of changed contacts, which goes: the server deletes it after 90 days, and after an uninstall nobody would.
    foreach ($f in @('signature-backups\rehearsal\kept.htm', 'scratch\attachments\kept.txt', 'contacts\20261003T090000Z-ab12\journal.jsonl')) { $at = Join-Path $own $f; New-Item -ItemType Directory -Force -Path (Split-Path -Parent $at) | Out-Null; [System.IO.File]::WriteAllText($at, 'kept') }
    function Get-OwnFiles { return @(Get-ChildItem -LiteralPath $own -Recurse -File -Force -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName.Substring($own.Length + 1) } | Where-Object { $_ -notmatch '^(Setup[\\.]|dotnet|tmp\\|contacts\\|outlook-sessions\.txt$)' } | Sort-Object) }
    $kept = @(Get-OwnFiles)
    $before = @(Get-SettingLines $AppKey)
    [System.IO.File]::WriteAllLines((Join-Path $results "settings-before-$Label.txt"), $before)
    # RegisterAI still at work when the uninstaller arrives: its file is held, as Windows holds a running program's, until
    # the uninstaller says in its log that it waits.
    $registerAi = Join-Path $SetupDir 'RegisterAI\RegisterAI.exe'
    $busy = $null
    if (Test-Path -LiteralPath $registerAi) { $busy = [System.IO.File]::Open($registerAi, 'Open', 'Read', 'Read') }
    $clock = [System.Diagnostics.Stopwatch]::StartNew()
    $p = Start-Uninstall $Label
    $waits = $null
    if ($busy) {
        $waits = Wait-Until 180 {
            try {
                $read = New-Object System.IO.StreamReader ([System.IO.File]::Open((Join-Path $results "uninstall-$Label.log"), 'Open', 'Read', 'ReadWrite'))
                try { $read.ReadToEnd() -match 'RegisterAI is still running, or something else holds its file' } finally { $read.Dispose() }
            }
            catch { $false }
        }
        Start-Sleep -Seconds 5
        $busy.Dispose()
    }
    [void]$p.WaitForExit(300000)
    $gone = Wait-Until 120 { @(Get-UninstallProcesses).Count -eq 0 }
    $took = [math]::Round($clock.Elapsed.TotalSeconds, 1)
    Start-Sleep -Seconds 2
    $after = @(Get-SettingLines $AppKey)
    [System.IO.File]::WriteAllLines((Join-Path $results "settings-after-$Label.txt"), $after)
    $s = Get-InstalledState
    Add-Check 'the uninstaller takes OutlookAI out' ($gone -and -not $s.version -and -not $s.manifest) "$took s, exit $($p.ExitCode), version '$($s.version)', manifest '$($s.manifest)'"
    $lost = @(Get-SettingsLost $before $after)
    $theirs = @($lost | Where-Object { $_ -match $Choices })
    Add-Check 'every setting is still there, as the changelog says' ($after.Count -gt 0 -and $lost.Count -eq 0) "$($before.Count) value(s) before, $($after.Count) after; gone or changed but setup's own and the AI apps' records: $($lost.Count), $($theirs.Count) of them a choice of the person's: $($theirs -join '; ')"
    $log = Join-Path $results "uninstall-$Label.log"
    $said = @()
    if (Test-Path -LiteralPath $log) { $said = @([System.IO.File]::ReadAllLines($log) | Where-Object { $_ -match 'Settings: ' } | ForEach-Object { ($_ -replace '^\S+ \S+\s+', '') }) }
    Add-Check 'the uninstaller set the settings aside and put them back' (@($said | Where-Object { $_ -match 'is now called' }).Count -eq 2 -and -not (Test-Path -LiteralPath $KeptKey)) "$($said -join ' ')"
    if ($busy) { Add-Check 'and waits for a RegisterAI that still runs' ([bool]$waits) "it said so in its log: $([bool]$waits); its file was held for 5 s after that" }
    $now = @(Get-OwnFiles)
    $miss = @($kept | Where-Object { $_ -notin $now })
    Add-Check 'the audit log, signature backups, saved attachments and the rest of the person''s own files stay' ($miss.Count -eq 0 -and $kept.Count -ge 2) "$($kept.Count) before, gone: $($miss -join ', ')"
    $left = @()
    if ($after -match '\\OutlookAI\\InstallDir = ') { $left += 'InstallDir' }
    if (Test-Path -LiteralPath $SetupDir) { $left += "the Setup folder with $(@(Get-SetupFiles '').Count) file(s)" }
    $left += @(Get-WhatIsBeside)
    foreach ($f in @('dotnet', 'dotnet-setup.log', 'tmp', 'contacts', 'outlook-sessions.txt')) { if (Test-Path -LiteralPath (Join-Path $own $f)) { $left += $f } }
    if (Test-Path -LiteralPath $AddInKey) { $left += 'the add-in''s registration' }
    # 15.0 and 17.0: only v3.1.0.325 and earlier wrote there, and an uninstall after the update has to take those too.
    foreach ($v in @('15.0', '16.0', '17.0')) { if ($null -ne (Get-ItemProperty -LiteralPath "HKCU:\Software\Microsoft\Office\$v\Outlook\Resiliency\DoNotDisableAddinList" -ErrorAction SilentlyContinue).OutlookAI) { $left += "the 'do not disable' value of $v" } }
    if (@(Get-ChildItem Cert:\CurrentUser\TrustedPublisher -ErrorAction SilentlyContinue | Where-Object { $_.Subject -like '*OutlookAI*' }).Count -gt 0) { $left += 'the certificate in TrustedPublisher' }
    $only = ''
    if ($FromReleased) {
        $u = @([System.IO.File]::ReadAllLines((Join-Path $results 'files-updated.txt')))
        $r = @([System.IO.File]::ReadAllLines((Join-Path $results 'files-released.txt')))
        # An update leaves in place what only the released version had; the uninstall has to take that too.
        $only = "; the released version had $($r.Count) files, the updated one $($u.Count)"
    }
    Add-Check 'nothing of the program is left' ($left.Count -eq 0) "left: $($left -join ', ')$only"
    $script:facts.inclusionAfter = $s.trustEntries
    if ($config.aiApps) {
        $e = Get-AppEntries $Label
        Add-Check 'no entry of OutlookAI''s is left in Claude Code or Codex, and the others'' are' ($e.Claude.command -eq '' -and -not $e.Claude.rule -and $e.Codex.command -eq '' -and $e.Others) $e.Text
    }
}

# A process of the updater's or of setup's: OutlookAI-<random>.exe and Inno Setup's own .tmp beside it.
$SetupProgram = '^OutlookAI-'
function Get-SetupProcesses { return @(Get-Process -Name 'OutlookAI-*' -ErrorAction SilentlyContinue) }

try {
    # A person's screen. On the guest's own 1024x768 Outlook's one-line ribbon has no room for the OutlookAI group and
    # puts it behind its "..." button, as it does with any add-in's (2026-12-28).
    $script:facts.screen = "sees pixels $([OaiRehearsalDesk]::SeePixels()), set to 1920x1080: $([OaiRehearsalDesk]::SetScreen(1920, 1080)), scale $([OaiRehearsalDesk]::SetScale(100)) %"
    Start-Sleep -Milliseconds 500
    Move-PointerAway
    # The console this phase runs in, out of the pictures: 6 is SW_MINIMIZE.
    foreach ($w in @(Get-Windows | Where-Object { $_.Class -eq 'CASCADIA_HOSTING_WINDOW_CLASS' -or $_.Class -eq 'ConsoleWindowClass' })) { [void][OutlookAI.Core.AddIn.NativeWindows]::ShowWindow($w.Handle, 6) }

    if ($Phase -eq 'Install') {
        $ran = Invoke-SetupAsAPerson (Join-Path $Dir $config.releasedFile) 'released-setup'
        $script:facts.setupWindows = $ran.Windows
        Add-Check 'the released installer ends by itself' $ran.Ok $ran.Text
        $script:facts.files = @(Get-SetupFiles 'released').Count
        $now = Get-InstalledState
        $script:facts.installed = $now
        Add-Check "OutlookAI $($config.releasedVersion) is installed" ($now.version -eq $config.releasedVersion -and $now.files['OutlookAI.dll'] -eq $config.releasedVersion) "registered $($now.version), OutlookAI.dll $($now.files['OutlookAI.dll']), $($now.manifest)"
    }

    if ($Phase -eq 'FirstStart') {
        # The one choice of a person's that this version keeps - "do not register in Claude Code", where the run is about
        # that; with its entry there it stores the yes itself - and a value no version knows: the update has to leave both.
        New-Item -Path "$AppKey\Mcp" -Force | Out-Null
        if ($config.claudeCode -ne 'on') { New-ItemProperty -LiteralPath "$AppKey\Mcp" -Name 'GlobalRegistrationEnabled' -PropertyType DWord -Value 0 -Force | Out-Null }
        New-ItemProperty -LiteralPath $AppKey -Name 'RehearsalMark' -PropertyType String -Value 'kept' -Force | Out-Null

        $o = Start-OutlookAsAPerson -AnswerTrust
        $script:facts.start = [ordered]@{ seconds = $o.Seconds; asked = $o.Asked }
        Add-Check 'Outlook opens with the released add-in' ($null -ne $o.Window) "$($o.Seconds) s; it asked: $($o.Asked -join ', ')"
        $file = Wait-Until 180 {
            $got = @(Read-ServerLog | Where-Object { $_.host -eq 'release-assets.githubusercontent.com' -and "$($_.status)" -eq '200' })
            if ($got.Count -gt 0) { @(Get-ChildItem -Path (Join-Path $env:TEMP 'OutlookAI-*.exe') -ErrorAction SilentlyContinue) | Select-Object -First 1 }
        }
        Start-Sleep -Seconds 8
        $log = @(Read-ServerLog | Where-Object { $_.agent -eq 'OutlookAI-Updater' })
        Add-Check 'it polled GitHub and downloaded the candidate' ($log.Count -gt 0 -and $null -ne $file) ((@($log | ForEach-Object { "$($_.host) $($_.status) $($_.bytes) bytes" })) -join '; ')
        $kept = ($null -ne $file -and (Test-Path -LiteralPath $file.FullName))
        $hash = ''
        if ($kept) { $hash = (Get-FileHash -LiteralPath $file.FullName -Algorithm SHA256).Hash }
        Add-Check 'it accepted the installer: a refused one is deleted at once' ($kept -and $hash -eq $config.candidateSha256) "$(if ($file) { $file.Name }), sha256 $hash"
        $mail = Open-NewMail
        $line = ''
        if ($mail) { $line = Get-VersionLine $mail; Move-PointerAway; Save-Picture 'released-pane-update-ready'; $script:facts.pane = (Get-PaneEdges $mail).Text; Note "its pane: $($script:facts.pane)"; $script:facts.cursor = (Set-CursorInBox (Find-Control $mail '' 'WindowsForms10.EDIT*')).Text; Note $script:facts.cursor; Close-WithoutSaving $mail }
        # Bigger data files, switched off as a person does in this version's settings window: the update has to leave that.
        New-ItemProperty -LiteralPath "$AppKey\Tuning" -Name 'OstEnabled' -PropertyType DWord -Value 0 -Force | Out-Null
        $script:facts.versionLine = $line
        Add-Check 'its pane says that the update waits for Outlook to close' ($line -match 'installs on close|close Outlook to install') "'$line'"
        [System.IO.File]::WriteAllLines((Join-Path $state 'settings-before.txt'), @(Get-SettingLines $AppKey))
        if ($config.aiApps) {
            $e = Get-AppEntries 'released'
            $kept = (Get-ItemProperty -LiteralPath "$AppKey\Mcp").GlobalRegistrationEnabled
            Add-Check 'the released version keeps to what the person has in Claude Code' ($e.Others -and $kept -eq [int]($config.claudeCode -eq 'on')) "its setting $kept; $($e.Text)"
        }
    }

    if ($Phase -eq 'Update') {
        $agent = $null
        if ($config.withServer) {
            . (Join-Path $PSScriptRoot 'McpStdioClient.ps1')
            try {
                $agent = Start-McpStdioServer -ServerExe $ServerExe -ClientName 'release-rehearsal' -TimeoutSeconds 120
                # On a busy PC Outlook can turn the first question down, and 3.1.0.325 marks no answer as an error.
                $connected = Wait-Until 60 { $script:said = ([string]@((Invoke-McpToolCall -Session $agent -Tool 'list_accounts').result.content)[0].text) -replace '\s+', ' '; $script:said -match '"accounts"' }
                Add-Check 'an agent''s mail server of the released version is connected to Outlook' ([bool]$connected) $script:said
            }
            catch { Add-Check 'an agent''s mail server of the released version is connected to Outlook' $false $_.Exception.Message }
        }
        $c = Close-OutlookAsAPerson
        $script:facts.outlookClosed = [ordered]@{ closed = $c.Closed; seconds = $c.Seconds; left = $c.Left }
        Add-Check 'Outlook ends when its window is closed' $c.Closed "$($c.Seconds) s $($c.Left)"
        $ran = Watch-Update
        $script:facts.setupStartedAfterSeconds = $ran.After
        Add-Check 'the update starts by itself after that' $ran.Started "$($ran.After) s after Outlook had ended"
        $script:facts.setupSeconds = $ran.Seconds
        $script:facts.setupWindows = $ran.Windows
        Add-Check 'setup ends by itself, nobody asked anything' $ran.Ended "about $($ran.Seconds) s; its windows: $($ran.Windows -join ', ')"
        Test-AfterUpdate
        if ($agent) {
            $gone = $agent.Process.WaitForExit(5000)
            Add-Check 'the old mail server was stopped for the update' $gone "exited $gone"
            [void](Stop-McpStdioServer -Session $agent -WaitMilliseconds 5000 -KillIfStillRunning)
        }
        Save-Picture 'after-the-update'
    }

    if ($Phase -eq 'HeldUpdate') {
        # A program has a file of OutlookAI's open: this script.
        $before = @(Get-ProgramLines)
        function Get-Downloads { return @(Read-ServerLog | Where-Object { $_.host -eq 'release-assets.githubusercontent.com' -and "$($_.status)" -eq '200' }).Count }
        $fetched = Get-Downloads
        $held = [System.IO.File]::Open((Join-Path $SetupDir 'OutlookAI.vsto'), 'Open', 'Read', 'Read')
        try {
            $c = Close-OutlookAsAPerson
            Add-Check 'Outlook ends when its window is closed' $c.Closed "$($c.Seconds) s $($c.Left)"
            $ran = Watch-Update
        }
        finally { $held.Dispose() }
        Add-Check 'an update that finds a file of OutlookAI''s in use ends by itself, nobody asked anything' ($ran.Ended -and @($ran.Windows | Where-Object { $_ -match '#32770' }).Count -eq 0) "started $($ran.Started), about $($ran.Seconds) s; its windows: $($ran.Windows -join ', ')"
        Add-UntouchedCheck 'and leaves the version that was there as it was, its mail server too, and its own installer beside it' $before $config.releasedVersion -Refused
        $o = Start-OutlookAsAPerson
        Add-Check 'Outlook opens with that version and asks nothing' ($null -ne $o.Window -and @($o.Asked).Count -eq 0) "$($o.Seconds) s; it asked: $($o.Asked -join ', ')"
        $again = Wait-Until 180 { (Get-Downloads) -gt $fetched }
        Start-Sleep -Seconds 20
        Add-Check 'and fetches the update again, once' ([bool]$again -and (Get-Downloads) -eq $fetched + 1) "downloads before $fetched, now $(Get-Downloads)"

        # That one is refused as well, by a mail server that setup may not stop: this time it says so.
        $server = Start-AdminServer
        $c = Close-OutlookAsAPerson
        $first = Invoke-Answer $SetupProgram 'Retry' 'Retry' 'update-names-the-administrator' 120
        $second = Invoke-Answer $SetupProgram 'Retry' 'Cancel' 'update-asks-again' 120
        [void](Wait-Until 30 { @(Get-SetupProcesses).Count -eq 0 })
        Add-Check 'the second update that is refused says why: a mail server that runs as administrator' ([bool]$server -and $c.Closed -and $first -match 'An AI app that runs as administrator uses its mail server\. Please close that app, then click Retry' -and $second -eq $first) "the server: $($server.Id), $script:adminTask; it asked: $first; and after Retry: $second"
        $still = @(Get-Process -Name 'OutlookAI.McpServer' -ErrorAction SilentlyContinue).Count
        [void](Stop-AdminServer)
        Add-UntouchedCheck 'and Cancel leaves the version that was there as it was, and the installer beside it' $before $config.releasedVersion -Refused
        Add-Check 'setup let that mail server run' ($still -gt 0) "$still running after Cancel"
        $o = Start-OutlookAsAPerson
        Add-Check 'Outlook opens with that version again' ($null -ne $o.Window -and @($o.Asked).Count -eq 0) "$($o.Seconds) s; it asked: $($o.Asked -join ', ')"
        $again = Wait-Until 180 { (Get-Downloads) -gt $fetched + 1 }
        Start-Sleep -Seconds 20
        Add-Check 'and fetches the update once more' ([bool]$again -and (Get-Downloads) -eq $fetched + 2) "downloads now $(Get-Downloads)"

        # By hand, with Outlook open and a file of OutlookAI's in use by something else.
        $before = @(Get-ProgramLines)
        $held = [System.IO.File]::Open((Join-Path $SetupDir 'OutlookAI.vsto'), 'Open', 'Read', 'Read')
        try {
            $p = Start-Process -FilePath (Join-Path $Dir $config.candidateFile) -PassThru
            $page = Invoke-Answer $SetupProgram 'Install' 'Install' 'candidate-setup' 120
            $first = Invoke-Answer $SetupProgram 'Retry' 'Retry' 'setup-names-the-folder' 90
            $second = Invoke-Answer $SetupProgram 'Retry' 'Cancel' 'setup-asks-again' 90
            $ended = $p.WaitForExit(60000)
        }
        finally { $held.Dispose() }
        Add-Check 'setup''s page says that Outlook is open, and what to do' ($page -match 'Outlook is open\. Close it and open it again afterwards') $page
        Add-Check 'by hand, setup says which folder is in use, and asks again while it is' ($first -match 'A program uses its folder, ' -and $first.Contains($SetupDir) -and $first -match 'Please close it, then click Retry' -and $second -eq $first) "it asked: $first; and after Retry: $second"
        Add-UntouchedCheck 'and Cancel leaves the version that was there as it was' $before $config.releasedVersion -Refused
        Add-Check 'Outlook stays open, and setup has ended' ($ended -and $null -ne (Get-ExplorerWindow)) "ended $ended, exit $(if ($ended) { $p.ExitCode })"
        [System.IO.File]::WriteAllLines((Join-Path $state 'settings-before.txt'), @(Get-SettingLines $AppKey))
    }

    if ($Phase -eq 'AbortedSetup') {
        # A file that only this folder has, so that the version that was there can be told from a new one.
        [System.IO.File]::WriteAllText((Join-Path $SetupDir 'McpServer\the-version-before.txt'), 'before')
        $before = @(Get-ProgramLines)
        $s = Start-SetupUntilItWrites
        [OaiRehearsalDesk]::Press()
        $asked = Invoke-Answer $SetupProgram 'Yes' 'Yes' 'cancel-while-it-writes' 60
        $ended = $s.Process.WaitForExit(120000)
        Add-Check 'a person cancels setup while it writes its files' ($s.Writes -and $asked -match 'Exit Setup' -and $ended -and $s.Process.ExitCode -ne 0) "it had set the version aside: $($s.Writes); it asked: $asked; ended $ended, exit $(if ($ended) { $s.Process.ExitCode })"
        Add-UntouchedCheck 'and the version that was there is back, whole' $before $config.candidateVersion
        $o = Start-OutlookAsAPerson
        Add-Check 'Outlook opens with it and asks nothing' ($null -ne $o.Window -and @($o.Asked).Count -eq 0) "$($o.Seconds) s; it asked: $($o.Asked -join ', ')"
        $h = Get-ServerHealth 'after-the-abort'
        Add-Check 'and its mail server answers an agent' $h.Ok $h.Text
        $c = Close-OutlookAsAPerson
        Add-Check 'Outlook ends' $c.Closed "$($c.Seconds) s $($c.Left)"

        # The same, ended by force, as by a power cut.
        $s = Start-SetupUntilItWrites
        Start-Sleep -Milliseconds 150
        $ended = @(Get-SetupProcesses | ForEach-Object { $_.Kill(); $_.ProcessName })
        [void](Wait-Until 20 { @(Get-SetupProcesses).Count -eq 0 })
        $half = @(Get-ProgramLines).Count
        Add-Check 'a setup is ended by force while it writes its files' ($s.Writes -and $half -lt $before.Count -and (Test-Path -LiteralPath "$SetupDir.previous\McpServer\the-version-before.txt")) "ended: $($ended -join ', '); $half of $($before.Count) files there; beside them: $(@(Get-WhatIsBeside) -join ', ')"
        # What a person finds then, and does.
        $o = Start-OutlookAsAPerson
        Save-Picture 'outlook-after-a-setup-ended-by-force'
        $c = Close-OutlookAsAPerson
        Add-Check 'Outlook opens without OutlookAI then, asks nothing, and ends' ($null -ne $o.Window -and @($o.Asked).Count -eq 0 -and $c.Closed) "after $($o.Seconds) s; it showed: $($o.Asked -join ', '); LoadBehavior $((Get-ItemProperty -LiteralPath $AddInKey).LoadBehavior); closed $($c.Closed) $($c.Left)"
        $ran = Invoke-SetupAsAPerson (Join-Path $Dir $config.candidateFile) 'setup-again-after-force'
        Add-Check 'the installer, run again by hand, ends by itself' $ran.Ok $ran.Text
        $now = Get-InstalledState
        $files = @(Get-SetupFiles 'after-force')
        $missing = @($before | ForEach-Object { ($_ -split '\|')[0] } | Where-Object { $_ -notin $files -and $_ -ne 'McpServer\the-version-before.txt' })
        Add-Check 'and OutlookAI is whole, with nothing left beside it' ($now.version -eq $config.candidateVersion -and $now.loadBehavior -eq 3 -and $missing.Count -eq 0 -and @(Get-WhatIsBeside).Count -eq 0 -and $files -notcontains 'McpServer\the-version-before.txt') "$($files.Count) files, missing: $($missing -join ', '); LoadBehavior $($now.loadBehavior); beside them: $(@(Get-WhatIsBeside) -join ', ')"
        $o = Start-OutlookAsAPerson
        Add-Check 'Outlook opens with it and asks nothing' ($null -ne $o.Window -and @($o.Asked).Count -eq 0) "$($o.Seconds) s; it asked: $($o.Asked -join ', ')"
        $h = Get-ServerHealth 'after-force'
        Add-Check 'and its mail server answers an agent' $h.Ok $h.Text
        $c = Close-OutlookAsAPerson
        Add-Check 'Outlook ends' $c.Closed "$($c.Seconds) s $($c.Left)"
    }

    if ($Phase -eq 'LeftAlone') {
        . (Join-Path $PSScriptRoot 'McpStdioClient.ps1')
        # An agent's question that needs Outlook, which is closed.
        function Get-MailAnswer {
            $s = Start-McpStdioServer -ServerExe $ServerExe -ClientName 'release-rehearsal' -TimeoutSeconds 120
            try { return ([string]@((Invoke-McpToolCall -Session $s -Tool 'list_accounts').result.content)[0].text) -replace '\s+', ' ' }
            finally { [void](Stop-McpStdioServer -Session $s -WaitMilliseconds 5000 -KillIfStillRunning) }
        }
        $before = @(Get-ProgramLines)
        $server = Start-AdminServer
        $p = Start-SilentUpdate
        $first = $p.WaitForExit(120000)
        $p = Start-SilentUpdate
        $w = Wait-Until 120 { @(Get-Windows | Where-Object { $_.Process -match $SetupProgram } | Where-Object { Find-Control $_ 'Retry' }) | Select-Object -First 1 }
        $clock = [System.Diagnostics.Stopwatch]::StartNew()
        Save-Picture 'a-message-that-nobody-answers'
        $said = ''
        if ($w) { $said = (@(Get-Texts $w) -join ' | ') -replace '\s+', ' ' }
        $refused = Get-MailAnswer
        $third = Start-SilentUpdate
        $quiet = $third.WaitForExit(60000)
        $byHand = Start-Process -FilePath (Join-Path $Dir $config.candidateFile) -PassThru
        $why = Invoke-Answer $SetupProgram 'Retry' 'Cancel' 'a-setup-beside-another' 60 -Saying 'already'
        $gone = $byHand.WaitForExit(60000)
        $ended = $p.WaitForExit(420000)
        $seconds = [int]$clock.Elapsed.TotalSeconds
        Add-Check 'beside it another update by itself ends quietly, and a setup by hand says why it waits' ($quiet -and $third.ExitCode -eq 1 -and $why -match 'OutlookAI is being installed, updated or uninstalled already' -and $gone) "the update: ended $quiet, exit $(if ($quiet) { $third.ExitCode }); by hand: $why; ended $gone"
        Add-Check 'the message of an update that nobody answers ends by itself after five minutes' ([bool]$server -and $first -and [bool]$w -and $said -match 'ends by itself after five minutes' -and $ended -and $seconds -ge 285 -and $seconds -le 330) "the server: $($server.Id), $script:adminTask; it said: $said; ended $ended after $seconds s"
        [void](Stop-AdminServer)
        Add-UntouchedCheck 'and leaves the version that was there as it was, and the installer beside it' $before $config.candidateVersion -Refused
        $answer = Get-MailAnswer
        Add-Check 'an agent''s mail call is refused while that message stands, and works again after it' ($refused -match 'OutlookAI is being updated' -and $answer -match '"accounts"') "while it stood: $refused; after it: $answer"
        $o = Start-OutlookAsAPerson
        $c = Close-OutlookAsAPerson
        Add-Check 'Outlook opens and ends' ($null -ne $o.Window -and @($o.Asked).Count -eq 0 -and $c.Closed) "$($o.Seconds) s; it asked: $($o.Asked -join ', '); closed after $($c.Seconds) s $($c.Left)"
    }

    if ($Phase -eq 'EmptyMoment') {
        # Setup is held still while the folder is empty, so that Outlook, which takes seconds to start, meets that moment.
        $s = Start-SetupUntilItWrites
        $setups = @(Get-SetupProcesses)
        foreach ($p in $setups) { [void][OaiRehearsalDesk]::NtSuspendProcess($p.Handle) }
        $there = Test-Path -LiteralPath $ServerExe
        $o = $null
        try { $o = Start-OutlookAsAPerson -Seconds 120 }
        finally { foreach ($p in $setups) { [void][OaiRehearsalDesk]::NtResumeProcess($p.Handle) } }
        Save-Picture 'outlook-in-the-empty-moment'
        Add-Check 'an Outlook that opens while OutlookAI''s folder is empty starts without it and asks nothing' ($s.Writes -and -not $there -and $null -ne $o.Window -and @($o.Asked).Count -eq 0) "after $($o.Seconds) s; it showed: $($o.Asked -join ', ')"
        $ended = $s.Process.WaitForExit(180000)
        $now = Get-InstalledState
        Add-Check 'and setup finishes beside it, with the add-in on' ($ended -and $s.Process.ExitCode -eq 0 -and $now.loadBehavior -eq 3 -and $now.version -eq $config.candidateVersion -and @(Get-WhatIsBeside).Count -eq 0) "ended $ended, exit $(if ($ended) { $s.Process.ExitCode }); LoadBehavior $($now.loadBehavior); beside the folder: $(@(Get-WhatIsBeside) -join ', ')"
        $c = Close-OutlookAsAPerson
        Add-Check 'Outlook ends' $c.Closed "$($c.Seconds) s $($c.Left)"
        $after = (Get-ItemProperty -LiteralPath $AddInKey).LoadBehavior
        $o = Start-OutlookAsAPerson -TimeLoad
        $done = Get-AddInStart
        Add-Check 'the next Outlook has OutlookAI in it' ($null -ne $o.Window -and $null -ne $done) "LoadBehavior $after after the first one ended; OutlookAI started: $done; it asked: $($o.Asked -join ', ')"
        $seconds = Get-LoadSeconds
        $script:facts.loadSeconds = $seconds
        Add-Check 'and it had started within the three seconds that setup leaves it' ($null -ne $seconds -and $seconds -lt 3) "$seconds s from Office's loader for such add-ins, seen at $script:loadBegun, until OutlookAI had started"
        $c = Close-OutlookAsAPerson
        Add-Check 'Outlook ends then too' $c.Closed "$($c.Seconds) s $($c.Left)"
    }

    if ($Phase -eq 'OpenUninstall') {
        $uninstaller = '^(_unins|_iu|unins0)'
        $o = Start-OutlookAsAPerson -AnswerTrust
        Add-Check 'Outlook opens with OutlookAI in it' ($null -ne $o.Window -and $null -ne (Get-AddInStart)) "$($o.Seconds) s; it asked: $($o.Asked -join ', ')"
        [void](Start-Uninstall 'open-outlook' -ByHand)
        [void](Invoke-Answer $uninstaller 'Yes' 'Yes' 'uninstall')
        $done = Invoke-Answer $uninstaller 'OK' 'OK' 'uninstalled' 120
        $ended = Wait-Until 60 { @(Get-UninstallProcesses).Count -eq 0 }
        Add-Check 'an uninstall by hand goes on beside it, and says that this Outlook keeps OutlookAI until it is closed' ($done -match 'successfully removed.*An Outlook that is open keeps it until you close that Outlook' -and [bool]$ended -and $null -ne (Get-ExplorerWindow)) "it said: $done; ended $([bool]$ended); Outlook still open: $($null -ne (Get-ExplorerWindow))"
        Add-Check 'nothing of the program is left' (-not (Get-InstalledState).version -and -not (Test-Path -LiteralPath $SetupDir) -and @(Get-WhatIsBeside).Count -eq 0 -and -not (Get-AtNextSignIn $AtNextSignInName)) "the Setup folder: $(@(Get-SetupFiles '').Count) file(s); beside it: $(@(Get-WhatIsBeside) -join ', ')"
        $c = Close-OutlookAsAPerson
        Add-Check 'that Outlook ends' $c.Closed "$($c.Seconds) s $($c.Left)"
        $o = Start-OutlookAsAPerson
        Add-Check 'and the next one opens without OutlookAI and asks nothing' ($null -ne $o.Window -and @($o.Asked).Count -eq 0 -and $null -eq (Get-AddInStart)) "$($o.Seconds) s; it asked: $($o.Asked -join ', ')"
        $c = Close-OutlookAsAPerson
        Add-Check 'Outlook ends' $c.Closed "$($c.Seconds) s $($c.Left)"

        # Beside a mail server that Windows does not let the uninstaller stop: what that one runs leaves the folder.
        $ran = Invoke-SetupAsAPerson (Join-Path $Dir $config.candidateFile) 'candidate-setup'
        Add-Check 'the candidate''s setup, run after that, ends by itself' $ran.Ok $ran.Text
        $server = Start-AdminServer
        [void](Start-Uninstall 'server-runs' -ByHand)
        [void](Invoke-Answer $uninstaller 'Yes' 'Yes' 'uninstall-beside-a-server')
        $done = Invoke-Answer $uninstaller 'OK' 'OK' 'uninstalled-beside-a-server' 300
        $ended = Wait-Until 60 { @(Get-UninstallProcesses).Count -eq 0 }
        $command = Get-AtNextSignIn $AtNextSignInName
        $held = @(Get-ChildItem -LiteralPath "$SetupDir.unwanted" -Recurse -File -ErrorAction SilentlyContinue)
        # What was set aside shows that the server ran and was not stopped. One that was still starting ends by itself then,
        # because a file it had yet to load is gone, so whether it runs on is told and not checked.
        $still = @(Get-Process -Name 'OutlookAI.McpServer' -ErrorAction SilentlyContinue | ForEach-Object { "$($_.Id) since $($_.StartTime), $($_.Threads.Count) thread(s)" })
        $folders = @($SetupDir, (Join-Path $env:LOCALAPPDATA 'OutlookAI\dotnet') | Where-Object { Test-Path -LiteralPath $_ } | ForEach-Object { $_; Get-ChildItem -LiteralPath $_ -Recurse -Force | ForEach-Object { $_.FullName } })
        Add-Check 'an uninstall takes OutlookAI out beside a mail server that runs as administrator, and sets aside what that one runs' ($null -ne $server -and [bool]$ended -and -not (Get-InstalledState).version -and $folders.Count -eq 0 -and $held.Count -gt 0) "the server: $($server.Id), running afterwards: $($still -join '; '); left in its place: $($folders -join ', '); set aside: $($held.Count) file(s)"
        Add-Check 'and it says that Windows deletes that' ($done -match 'was removed from your computer\. A program still uses some of its files\. Windows deletes those the next time you sign in\.') "it said: $done"
        Add-Check 'Windows is asked to delete that at the next sign-in, and only that' ($command -match '\\rundll32\.exe advpack\.dll,DelNodeRunDLL32 "[^"]+\\OutlookAI\\Setup\.unwanted"$') $command
        [void](Stop-AdminServer)
        if ($command) {
            $a = $command.IndexOf(' ')
            [void](Start-Process -FilePath $command.Substring(0, $a) -ArgumentList $command.Substring($a + 1) -PassThru).WaitForExit(60000)
        }
        Add-Check 'and that command, run as Windows runs it, leaves nothing' (@(Get-WhatIsBeside).Count -eq 0 -and -not (Test-Path -LiteralPath $SetupDir)) "beside the Setup folder: $(@(Get-WhatIsBeside) -join ', ')"
    }

    if ($Phase -eq 'UpdateStalls') {
        # Setup asks for the runtime, gets half of it and then nothing more, on a connection that stays open.
        $c = Close-OutlookAsAPerson
        Add-Check 'Outlook ends when its window is closed' $c.Closed "$($c.Seconds) s $($c.Left)"
        $stalled = Wait-Until 180 { @(Read-ServerLog | Where-Object { "$($_.status)" -eq 'STALLED' }).Count -gt 0 }
        $clock = [System.Diagnostics.Stopwatch]::StartNew()
        Add-Check 'setup is at the runtime, and gets half of it' ([bool]$stalled) "$(@(Read-ServerLog | Where-Object { "$($_.status)" -eq 'STALLED' } | ForEach-Object { "$($_.bytes) bytes" }) -join ', ')"
        Start-Sleep -Seconds 20
        Save-Picture 'setup-waits-for-the-runtime'
        $o = Start-OutlookAsAPerson
        Save-Picture 'outlook-while-setup-waits'
        $still = @(Get-SetupProcesses).Count -gt 0
        Add-Check 'Outlook opens meanwhile, and asks nothing' ($null -ne $o.Window -and @($o.Asked).Count -eq 0) "$($o.Seconds) s, it asked: $($o.Asked -join ', '); setup still runs: $still"
        $ended = Wait-Until ($config.runtimeLimitSeconds + 90 - [int]$clock.Elapsed.TotalSeconds) { @(Get-SetupProcesses).Count -eq 0 }
        $script:facts.setupEndedAfterSeconds = [int]$clock.Elapsed.TotalSeconds
        if (-not $ended) { Save-Picture 'setup-still-waits' }
        Add-Check "setup ends by itself, within its $($config.runtimeLimitSeconds) s" ([bool]$ended) "$($script:facts.setupEndedAfterSeconds) s after the runtime stopped coming$(if (-not $ended) { "; still running: $(@(Get-SetupProcesses | ForEach-Object { $_.ProcessName }) -join ', '), the runtime's helper $(@(Get-Process -Name 'OutlookAI.RuntimeSetup' -ErrorAction SilentlyContinue).Count)" })"
        # The Outlook opened meanwhile saw setup at work. Now it starts OutlookAI up: it asks for the runtime itself, and gives up as setup did.
        $own = Wait-Until 60 { @(Get-Process -Name 'OutlookAI.RuntimeSetup' -ErrorAction SilentlyContinue).Count -gt 0 }
        Add-Check 'the Outlook opened meanwhile starts OutlookAI once setup is done' ([bool]$own) "it asked for the runtime: $([bool]$own)"
        [void](Wait-Until ($config.runtimeLimitSeconds + 90) { @(Get-Process -Name 'OutlookAI.RuntimeSetup' -ErrorAction SilentlyContinue).Count -eq 0 })
        Test-AfterUpdate
    }

    if ($Phase -eq 'SecondStart') {
        $polledBefore = @(Read-ServerLog | Where-Object { $_.agent -eq 'OutlookAI-Updater' }).Count
        $o = Start-OutlookAsAPerson -TimeLoad
        # The first start of this version, for which Office's runtime copies every file.
        $script:facts.start = [ordered]@{ seconds = $o.Seconds; asked = $o.Asked; loadSeconds = (Get-LoadSeconds) }
        Add-Check 'Outlook opens with the new version and asks nothing' ($null -ne $o.Window -and @($o.Asked).Count -eq 0) "$($o.Seconds) s; it asked: $(if (@($o.Asked).Count) { $o.Asked -join ', ' } else { 'nothing' })"
        Add-Check 'and no window of another program flashes up' ($script:flashes.Count -eq 0) "$($script:flashes -join ', ')"
        $w = Get-ExplorerWindow
        if (-not $w) { Complete-Phase }
        [void][OutlookAI.Core.AddIn.NativeWindows]::ShowWindow($w.Handle, 3)
        Start-Sleep -Seconds 3
        # The ribbon's buttons are no windows, so UI Automation reads them.
        $outlook = $Uia::FromHandle($w.Handle)
        $button = Wait-Until 60 {
            $g = Find-Named $outlook $Kind::Group 'OutlookAI'
            if ($g) { Find-Named $g $Kind::Button 'Settings' }
        }
        Save-Picture 'home-tab'
        $homeTab = Find-Named $outlook $Kind::TabItem 'Home'
        $onHome = $false
        if ($homeTab) { try { $onHome = $homeTab.GetCurrentPattern([System.Windows.Automation.SelectionItemPattern]::Pattern).Current.IsSelected } catch { } }
        Add-Check 'the OutlookAI group with its Settings button is on the Home tab' ($null -ne $button -and $onHome) "button $(if ($button) { "at $($button.Current.BoundingRectangle)" } else { 'not found' }), Home selected $onHome, add-in LoadBehavior $((Get-InstalledState).loadBehavior)"
        if (-not $button) { [System.IO.File]::WriteAllLines((Join-Path $results 'outlook-window-texts.txt'), @(Get-UiaTree $outlook 1500 | ForEach-Object { try { "$($_.Current.ControlType.ProgrammaticName) $($_.Current.Name)" } catch { } })); Complete-Phase }
        $r = $button.Current.BoundingRectangle
        [OaiRehearsalDesk]::Click([int]($r.X + $r.Width / 2), [int]($r.Y + $r.Height / 2))
        $s = Wait-Until 30 { Find-Window 'OutlookAI Settings' }
        Start-Sleep -Seconds 3
        Move-PointerAway
        Save-Picture 'settings'
        $texts = @()
        if ($s) { $texts = @(Get-Texts $s); [System.IO.File]::WriteAllLines((Join-Path $results 'settings-texts.txt'), $texts) }
        Add-Check 'the button opens OutlookAI Settings' ($texts.Count -gt 5) "$($texts.Count) texts on its first page"
        # The new version's own first poll: 30 s after Outlook started. GitHub's latest is what it is, so it stays.
        $polled = Wait-Until 90 { @(Read-ServerLog | Where-Object { $_.agent -eq 'OutlookAI-Updater' }).Count -gt $polledBefore }
        Start-Sleep -Seconds 10
        $new = @(Read-ServerLog | Where-Object { $_.agent -eq 'OutlookAI-Updater' } | Select-Object -Skip $polledBefore)
        $line = ''
        if ($s) { [void](Select-SettingsPage $s 'Version and updates'); $line = Get-VersionLine $s; Save-Picture 'settings-updates' }
        Add-Check 'the new version polls GitHub and finds nothing newer' ($polled -and $new.Count -eq 1 -and $new[0].host -eq 'api.github.com' -and (Test-VersionLine $line $config.candidateVersion)) "$((@($new | ForEach-Object { "$($_.host) $($_.status)" })) -join '; '); Settings says '$line'"
        $d = Compare-Lines @([System.IO.File]::ReadAllLines((Join-Path $state 'settings-before.txt'))) @(Get-SettingLines $AppKey)
        $script:facts.settings = [ordered]@{ changed = $d.Lost; new = $d.New }
        Add-Check 'the choices made before the update still stand' (@($d.Lost | Where-Object { $_ -match $Choices }).Count -eq 0) "what the new version rewrote: $($d.Lost -join '; ')"
        [System.IO.File]::WriteAllLines((Join-Path $results 'registry-after.txt'), @(Get-SettingLines $AppKey))
        if ($s) {
            # The AI apps tab: a switch for every app RegisterAI knows, whatever is on this PC. Only here is anything clicked in it.
            [void](Select-SettingsPage $s 'Mail server in the AI apps')
            [void](Wait-Until 60 { Test-AppsSettled $s })
            Move-PointerAway
            Save-Picture 'settings-ai-apps'
            $switches = Get-AppSwitches $s
            [System.IO.File]::WriteAllLines((Join-Path $results 'ai-apps-texts.txt'), @(@($switches | ForEach-Object { "[$(if ($_.On) { 'x' } else { ' ' })] $($_.Text)" }) + @(Get-Texts $s)))
            $claudeOn = $config.claudeCode -eq 'on'
            $wrong = @($switches | Where-Object { $_.On -ne ($claudeOn -or $_.Text -notlike '*Claude Code*') })
            Add-Check "OutlookAI Settings has a switch for each AI app$(if (-not $claudeOn) { ', and Claude Code''s is off' })" ($switches.Count -ge 2 -and $wrong.Count -eq 0) ((@($switches | ForEach-Object { "$($_.Text): $(if ($_.On) { 'on' } else { 'off' })" })) -join '; ')
            if ($config.aiApps) {
                foreach ($on in @((-not $claudeOn), $claudeOn)) {
                    $word = 'off'
                    if ($on) { $word = 'on' }
                    $box = @(Get-AppSwitches $s | Where-Object { $_.Text -like '*Claude Code*' }) | Select-Object -First 1
                    if ($box) { [OaiRehearsalDesk]::ClickOn($box.Handle) }
                    Start-Sleep -Seconds 1
                    [void](Wait-Until 90 { Test-AppsSettled $s })
                    Move-PointerAway
                    Save-Picture "claude-code-switched-$word"
                    $e = Get-AppEntries "switched-$word"
                    $now = @(Get-AppSwitches $s | Where-Object { $_.Text -like '*Claude Code*' }) | Select-Object -First 1
                    Add-Check "Claude Code's switch, clicked $word, $(if ($on) { 'puts OutlookAI''s entry there' } else { 'takes OutlookAI''s entry and rule out' }), and nothing else" ($now -and $now.On -eq $on -and (Test-ClaudeEntry $e.Claude $on) -and $e.Codex.command -eq $ServerExe -and $e.Others) $e.Text
                }
            }
            if ($config.aiApps -and $switches.Count -gt 0) {
                # The window closed right after a click, while RegisterAI is still at work: the work goes on without it.
                $box = @(Get-AppSwitches $s | Where-Object { $_.Text -like '*Claude Code*' }) | Select-Object -First 1
                [OaiRehearsalDesk]::ClickOn($box.Handle)
                Start-Sleep -Milliseconds 150
                [OaiRehearsalDesk]::Close($s.Handle)
                $closed = Wait-Until 30 { -not (Find-Window 'OutlookAI Settings') }
                Save-Picture 'closed-while-busy'
                [void](Wait-Until 60 { try { Test-ClaudeEntry (Get-AppEntries 'closed-while-busy').Claude (-not $claudeOn) } catch { $false } })
                $e = Get-AppEntries 'closed-while-busy'
                $s = Open-Settings
                $now = $null
                if ($s) { [void](Select-SettingsPage $s 'Mail server in the AI apps'); [void](Wait-Until 60 { Test-AppsSettled $s }); $now = @(Get-AppSwitches $s | Where-Object { $_.Text -like '*Claude Code*' }) | Select-Object -First 1; Save-Picture 'opened-again' }
                Add-Check 'a switch clicked and the window closed at once: the change is made, and the window shows it when it is opened again' ($closed -and $now -and $now.On -ne $claudeOn -and (Test-ClaudeEntry $e.Claude (-not $claudeOn)) -and $e.Others) "closed $closed; the switch then: $(if ($now) { $now.On } else { 'no window' }); $($e.Text)"
                if ($now -and $now.On -ne $claudeOn) { [OaiRehearsalDesk]::ClickOn($now.Handle); Start-Sleep -Seconds 1; [void](Wait-Until 90 { Test-AppsSettled $s }) }
            }
            if ($s) { [OaiRehearsalDesk]::Close($s.Handle) }
        }
        $h = Get-ServerHealth 'updated'
        Add-Check 'the installed mail server answers an agent, and is connected to Outlook' $h.Ok $h.Text
        # How a person on a small screen finds the group: a picture, not a check. Outlook's one-line ribbon keeps what has no
        # room behind the "..." button at its end, any add-in's group.
        [void][OaiRehearsalDesk]::SetScreen(1024, 768)
        Start-Sleep -Seconds 5
        try {
            $more = @(Get-UiaTree $outlook 1500 | Where-Object { try { $_.Current.Name -match '^(More|Overflow)' -and $_.Current.BoundingRectangle.Y -lt 200 } catch { $false } } | Sort-Object { $_.Current.BoundingRectangle.X })
            $script:facts.smallScreen = @($more | ForEach-Object { "$($_.Current.ControlType.ProgrammaticName) '$($_.Current.Name)' at $($_.Current.BoundingRectangle)" })
            if ($more.Count -gt 0) { $r = $more[-1].Current.BoundingRectangle; [OaiRehearsalDesk]::Click([int]($r.X + $r.Width / 2), [int]($r.Y + $r.Height / 2)); Start-Sleep -Seconds 2 }
        }
        catch { $script:facts.smallScreen = $_.Exception.Message }
        Save-Picture 'small-screen'
        [System.Windows.Forms.SendKeys]::SendWait('{ESC}')
        Note "on 1024x768: $($script:facts.smallScreen -join '; ')"
    }

    if ($Phase -eq 'Pane') {
        # The live pane tests' stand-in, compiled to where the pane starts Claude Code.
        $bin = $AppsDir
        New-Item -ItemType Directory -Force -Path $bin | Out-Null
        if ($config.aiApps) { Move-Item -LiteralPath $ClaudeExe -Destination "$ClaudeExe.kept" }
        # Asked to choose a signature, it names the first there is, as Claude names one from the list it is given.
        $signature = @((Get-SignatureFiles).Files | Where-Object { $_.Extension -eq '.htm' } | ForEach-Object { $_.BaseName } | Sort-Object) | Select-Object -First 1
        [System.IO.File]::WriteAllText((Join-Path $bin 'standin-signature'), [string]$signature)
        [System.IO.File]::WriteAllText((Join-Path $bin 'standin-body'), "Hello,`n`n$AnswerLine`n`nKind regards")
        $csc = Join-Path $env:SystemRoot 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
        $built = @(Invoke-NativeCommand { & $csc /nologo /target:exe "/out:$ClaudeExe" (Join-Path $Dir 'claude-stand-in.cs') 2>&1 }) -join ' '
        Add-Check 'the stand-in for Claude Code is where the pane starts it' (Test-Path -LiteralPath $ClaudeExe) "$ClaudeExe $built"
        $mail = Open-NewMail
        if (-not $mail) { Save-Picture 'no-new-mail'; Add-Check 'a new mail opens' $false 'no compose window within 90 s'; Complete-Phase }
        $line = Get-VersionLine $mail
        $draft = Find-Control $mail 'Draft new email'
        $box = Find-Control $mail '' 'WindowsForms10.EDIT*'
        Add-Check 'the pane stands beside a new mail, the new version''s' ($null -ne $draft -and $null -ne $box -and (Test-VersionLine $line $config.candidateVersion)) "version line '$line'"
        $edges = Add-PaneCheck $mail 'at 100 %'
        if ($draft -and $box) {
            $cursor = Set-CursorInBox $box
            if ($cursor.There) { [System.Windows.Forms.SendKeys]::SendWait($Instruction) }
            Start-Sleep -Milliseconds 700
            $typed = [OaiRehearsalDesk]::TypedIn($box)
            Save-Picture 'pane-instruction'
            Add-Check 'a click in the instruction box puts the cursor there, and it takes what is typed' ($typed -eq $Instruction) "$($cursor.Text); the box holds '$typed'"
            [OaiRehearsalDesk]::ClickOn($draft)
            Move-PointerAway
            # A draft that holds something is asked about first, by the button itself.
            $again = Wait-Until 3 { Find-Control $mail 'Replace the draft? Press again' }
            if ($again) { Save-Picture 'pane-asks-first'; Note 'the button asked whether to replace the draft; pressed again'; [OaiRehearsalDesk]::ClickOn($again); Move-PointerAway }
            $body = ''
            $attach = Connect-RunningOutlook
            [void](Wait-Until 120 {
                    try { $script:body = [string]$attach.App.ActiveInspector().WordEditor.Content.Text } catch { $script:body = '' }
                    $script:body.Contains($AnswerLine)
                })
            $body = $script:body
            Start-Sleep -Seconds 4
            $texts = @(Get-Texts $mail)
            [System.IO.File]::WriteAllLines((Join-Path $results 'pane-texts.txt'), $texts)
            Save-Picture 'pane-answer'
            if ($attach.App) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($attach.App) }
            [GC]::Collect(); [GC]::WaitForPendingFinalizers()
            Add-Check 'the answer is in the draft' ($body.Contains($AnswerLine)) (($body -replace '\s+', ' ').Trim())
            $asked = @(Get-ChildItem -Path (Join-Path $bin 'standin-message*') -ErrorAction SilentlyContinue | Sort-Object Name | ForEach-Object { [System.IO.File]::ReadAllText($_.FullName) }) -join "`r`n"
            [System.IO.File]::WriteAllText((Join-Path $results 'what-the-pane-asked.txt'), $asked)
            Add-Check 'and what was typed is what was asked' ($asked.Contains($Instruction)) "$($asked.Length) characters to the stand-in"
        }
        if ($edges) {
            # The pane made wider and narrower by its left edge, as a person drags it.
            $by = [int](($edges.Pane.Right - $edges.Pane.Left) / 2)
            foreach ($to in @(@('wider', (-1 * $by)), @('narrower', ($by + 60)))) {
                $x = (Get-PaneEdges $mail).Pane.Left - 5
                [OaiRehearsalDesk]::Drag($x, 700, $x + $to[1])
                Start-Sleep -Seconds 2
                Move-PointerAway
                Save-Picture "pane-$($to[0])"
                [void](Add-PaneCheck $mail "dragged $($to[0])")
            }
        }
        Close-WithoutSaving $mail
        # A quick button of the person's own with a longer name, stored as OutlookAI Settings stores it, and taken out again.
        $own = 'Translate to English'
        foreach ($k in @("$AppKey\Prompts", "$AppKey\Prompts\ButtonPrompts")) { if (-not (Test-Path -LiteralPath $k)) { New-Item -Path $k -Force | Out-Null } }
        New-ItemProperty -LiteralPath "$AppKey\Prompts\ButtonPrompts" -Name $own -PropertyType String -Value 'Translate the mail to English.' -Force | Out-Null
        New-ItemProperty -LiteralPath "$AppKey\Prompts" -Name 'Buttons' -PropertyType String -Value (@('Proofread', 'Revise', 'Shorten', 'Lengthen', 'Formal', 'Friendly', $own) -join "`n") -Force | Out-Null
        $mail = Open-NewMail
        if ($mail) {
            foreach ($wide in @(264, 204)) {
                $e = Get-PaneEdges $mail
                $by = $e.Pane.Right - $e.Pane.Left - $wide
                if ([math]::Abs($by) -gt 3) { [OaiRehearsalDesk]::Drag(($e.Pane.Left - 5), 700, ($e.Pane.Left - 5 + $by)); Start-Sleep -Seconds 2 }
                Move-PointerAway
                Start-Sleep -Seconds 1
                Save-Picture "own-button-at-$wide"
                $e = Add-PaneCheck $mail "with a button '$own' in it, about $wide wide"
                $button = Find-Control $mail $own
                $read = ''
                if ($button) { $read = Read-Screen ([OaiRehearsalDesk]::Box($button)) }
                Add-Check "a button '$own' shows its whole name in a pane about $wide wide" (($read -replace '\W', '') -eq ($own -replace '\W', '')) "on screen: '$read'"
                $line = @([OaiRehearsalDesk]::Controls($mail.Handle) | Where-Object { [OaiRehearsalDesk]::TextOf($_) -match '^v\d+\.\d+\.\d+' }) | Select-Object -First 1
                if ($line) { Note "the version line at ${wide}: '$([OaiRehearsalDesk]::TextOf($line))', on screen '$(Read-Screen ([OaiRehearsalDesk]::Box($line)))'" }
            }
            Close-WithoutSaving $mail
        }
        else { Add-Check "a new mail opens with a button '$own'" $false 'no compose window within 90 s' }
        Remove-ItemProperty -LiteralPath "$AppKey\Prompts" -Name 'Buttons'
        Remove-Item -LiteralPath "$AppKey\Prompts\ButtonPrompts" -Recurse
        $c = Close-OutlookAsAPerson
        Add-Check 'Outlook ends with the new version too, so the next update can come' $c.Closed "$($c.Seconds) s $($c.Left)"
        # It stays for as long as a draft it answered is open, and ends with it.
        $gone = Wait-Until 30 { @(Get-Process -Name claude -ErrorAction SilentlyContinue).Count -eq 0 }
        Add-Check 'and nothing of Claude Code''s runs on after that' ([bool]$gone) "$(@(Get-Process -Name claude -ErrorAction SilentlyContinue).Count) running"
        if ($config.aiApps) { Remove-Item -LiteralPath $ClaudeExe -Force; Move-Item -LiteralPath "$ClaudeExe.kept" -Destination $ClaudeExe }
        Start-Sleep -Seconds 5
        Add-Check 'and no second installer starts' (@(Get-SetupProcesses).Count -eq 0) "$(@(Get-SetupProcesses).Count) running"
    }

    if ($Phase -eq 'QuickPane') {
        # A request right after the start, while the start's pass over the AI apps runs: both start claude.exe - the real one,
        # with no login here - on the same settings files.
        if (-not $config.aiApps) { Add-Check 'nothing to check without AI apps' $true ''; Complete-Phase }
        $before = Get-AppEntries 'before-quick'
        $passed = [string](Get-ItemProperty -LiteralPath "$AppKey\Mcp" -ErrorAction SilentlyContinue).LastReconcileUtc
        $o = Start-OutlookAsAPerson -Quick
        $clock = [System.Diagnostics.Stopwatch]::StartNew()
        $mail = Open-NewMail -Quick
        $draft = $null
        if ($mail) { $draft = Find-Control $mail 'Draft new email' }
        if ($draft) {
            $cursor = Set-CursorInBox (Find-Control $mail '' 'WindowsForms10.EDIT*') -Quick
            [System.Windows.Forms.SendKeys]::SendWait($Instruction)
            [OaiRehearsalDesk]::ClickOn($draft)
            $at = [math]::Round($clock.Elapsed.TotalSeconds, 1)
            Start-Sleep -Milliseconds 700
            Save-Picture 'request-right-after-the-start'
            $stop = Find-Control $mail 'Stop'
            Note "asked $at s after Outlook's window; a Stop button: $([bool]$stop); $($cursor.Text)"
            $settled = Wait-Until 240 { -not (Find-Control $mail 'Stop') }
            $passes = Wait-Until 60 { $x = [string](Get-ItemProperty -LiteralPath "$AppKey\Mcp" -ErrorAction SilentlyContinue).LastReconcileUtc; $x -and $x -ne $passed }
            Start-Sleep -Seconds 5
            Save-Picture 'and-its-answer'
            [System.IO.File]::WriteAllLines((Join-Path $results 'quick-pane-texts.txt'), @(Get-Texts $mail))
            Add-Check 'a request right after the start ends, with an answer or with a reason' ([bool]$settled) "$(@(Get-Texts $mail | Where-Object { $_ -match 'Claude|log|error|fail' -and $_ -notmatch 'AI Assistant' }) -join ' | ')"
            Move-PointerAway
            Add-ErrorCheck $mail 'at 100 %'
            $e = Get-AppEntries 'after-quick'
            Add-Check 'and the AI apps'' settings hold what they held' ([bool]$passes -and $e.Text -eq $before.Text -and $e.Others) "the start's pass ran: $([bool]$passes); $($e.Text)"
            Close-WithoutSaving $mail
        }
        else { Save-Picture 'no-pane-right-after-the-start'; Add-Check 'a new mail with the pane opens right after the start' $false "Outlook's window after $($o.Seconds) s" }
        $c = Close-OutlookAsAPerson
        Add-Check 'Outlook ends' $c.Closed "$($c.Seconds) s $($c.Left)"
    }

    if ($Phase -eq 'Scaled') {
        $seen = @()
        foreach ($wanted in @(125, 150, 200)) {
            [void][OaiRehearsalDesk]::SetScreen(1920, 1080)
            $scale = [OaiRehearsalDesk]::SetScale($wanted)
            Start-Sleep -Seconds 3
            if ($seen -contains $scale) { Note "$wanted % is not offered: the screen shows $scale %"; continue }
            $seen += $scale
            [void](Start-OutlookAsAPerson)
            $mail = Open-NewMail
            if (-not $mail) { Save-Picture "no-new-mail-at-$scale"; Add-Check "a new mail opens at $scale %" $false 'no compose window within 90 s'; continue }
            Move-PointerAway
            Start-Sleep -Seconds 1
            Save-Picture "pane-at-$scale"
            $e = Add-PaneCheck $mail "at $scale %"
            if (Invoke-PaneError $mail) {
                Start-Sleep -Seconds 1
                Save-Picture "error-at-$scale"
                Add-ErrorCheck $mail "at $scale %"
                [void](Add-PaneCheck $mail "at $scale % with an error in it")
            }
            else { Save-Picture "no-error-at-$scale"; Add-Check "the pane says what is wrong at $scale %" $false (@(Get-Texts $mail) -join ' | ') }
            # A mail's window made so low that the pane has to scroll, with the error in it.
            [void][OaiRehearsalDesk]::MakeSmall($mail.Handle, 1500, 620)
            Start-Sleep -Seconds 3
            Move-PointerAway
            Save-Picture "small-window-at-$scale"
            $e = Add-PaneCheck $mail "in a low window at $scale %"
            Add-Check "the pane has a scroll bar in a low window at $scale %" ([bool]$e.Bar) $e.Text
            if ($e.Bar) {
                Add-ErrorCheck $mail "scrolled down in a low window at $scale %" -Scroll
                Save-Picture "small-window-scrolled-at-$scale"
                $e = Get-PaneEdges $mail
                Add-Check "scrolled down, its last button is free of the version line at $scale %" ($e.Under -eq '') $e.Under
            }
            Close-WithoutSaving $mail
            $c = Close-OutlookAsAPerson
            Add-Check "Outlook ends at $scale %" $c.Closed "$($c.Seconds) s $($c.Left)"
        }
        $script:facts.scales = $seen
        Add-Check 'this screen shows 150 %' ($seen -contains 150) "$($seen -join ', ') %"
        [void][OaiRehearsalDesk]::SetScreen(1920, 1080)
        [void][OaiRehearsalDesk]::SetScale(100)
    }

    if ($Phase -eq 'Uninstall') {
        Set-PersonsChoices
        Test-Uninstall 'uninstalled' -FromReleased
    }

    if ($Phase -eq 'InstallCandidate') {
        # The candidate alone, for a case that looks at one part of it.
        $ran = Invoke-SetupAsAPerson (Join-Path $Dir $config.candidateFile) 'candidate-setup'
        Add-Check 'the candidate''s own setup, double-clicked, ends by itself' $ran.Ok $ran.Text
        $o = Start-OutlookAsAPerson -AnswerTrust
        Add-Check 'Outlook opens with it' ($null -ne $o.Window) "$($o.Seconds) s; it asked: $($o.Asked -join ', ')"
        $c = Close-OutlookAsAPerson
        Add-Check 'Outlook ends' $c.Closed "$($c.Seconds) s $($c.Left)"
    }

    if ($Phase -eq 'NoCertificate') {
        # A setup that cannot install the certificate says what Outlook does then, so this measures it.
        $ran = Invoke-SetupAsAPerson (Join-Path $Dir $config.candidateFile) 'candidate-setup'
        Add-Check 'the candidate''s own setup, double-clicked, ends by itself' $ran.Ok $ran.Text
        $own = @(Get-ChildItem Cert:\CurrentUser\TrustedPublisher | Where-Object { $_.Subject -like '*OutlookAI*' })
        $own | Remove-Item
        $now = Get-InstalledState
        Add-Check 'its certificate is in no store of trusted publishers any more, and Outlook was never told to trust it' ($own.Count -eq 1 -and @($now.trustedPublishers | Where-Object { $_ -in @($own | ForEach-Object { $_.Thumbprint }) }).Count -eq 0 -and $now.trustEntries -eq 0) "it held $($own.Count); trust entries $($now.trustEntries)"
        $o = Start-OutlookAsAPerson -AnswerTrust
        Add-Check 'Outlook asks about OutlookAI, as it does with the certificate' (@($o.Asked) -contains $TrustPromptTitle) "$($o.Seconds) s; it asked: $($o.Asked -join ', '): $($script:facts.trustQuestion -join ' | ')"
        $s = Open-Settings
        $now = Get-InstalledState
        Add-Check 'and loads it once the person chose Install' ($null -ne $s -and $now.loadBehavior -eq 3 -and $now.trustEntries -eq 1) "OutlookAI Settings opens: $($null -ne $s); LoadBehavior $($now.loadBehavior), trust entries $($now.trustEntries)"
        if ($s) { [OaiRehearsalDesk]::Close($s.Handle) } else { Save-Picture 'no-settings' }
        $c = Close-OutlookAsAPerson
        Add-Check 'Outlook ends' $c.Closed "$($c.Seconds) s $($c.Left)"
        $o = Start-OutlookAsAPerson
        Add-Check 'the next start asks nothing' ($null -ne $o.Window -and @($o.Asked).Count -eq 0) "$($o.Seconds) s; it asked: $($o.Asked -join ', ')"
        $c = Close-OutlookAsAPerson
        Add-Check 'Outlook ends then too' $c.Closed "$($c.Seconds) s $($c.Left)"
    }

    if ($Phase -eq 'InstallAgain') {
        $ran = Invoke-SetupAsAPerson (Join-Path $Dir $config.candidateFile) 'candidate-setup'
        Add-Check 'the candidate''s own setup, double-clicked, ends by itself' $ran.Ok $ran.Text
        $o = Start-OutlookAsAPerson -AnswerTrust
        Add-Check 'Outlook opens with it' ($null -ne $o.Window) "$($o.Seconds) s; it asked: $($o.Asked -join ', ')"
        $s = Open-Settings
        if ($s) {
            $t = Test-PersonsChoices $s
            Move-PointerAway
            Save-Picture 'choices-in-use-again'
            Add-Check 'the choices from before the uninstall are in use again' $t.Ok $t.Text
            [OaiRehearsalDesk]::Close($s.Handle)
        }
        else { Save-Picture 'no-settings'; Add-Check 'OutlookAI Settings opens' $false 'no window' }
        $c = Close-OutlookAsAPerson
        Add-Check 'Outlook ends' $c.Closed "$($c.Seconds) s $($c.Left)"
    }

    if ($Phase -eq 'BrokenUninstall') {
        # An uninstall broken off, as a power cut would, at the worst moment: the settings stand under their other name.
        Set-PersonsChoices
        $before = @(Get-SettingLines $AppKey)
        [void](Start-Uninstall 'broken')
        $clock = [System.Diagnostics.Stopwatch]::StartNew()
        $aside = $false
        while (-not $aside -and $clock.Elapsed.TotalSeconds -lt 120) {
            $k = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey('Software\OutlookAI.KeptByUninstall')
            if ($k) { $aside = $true; $k.Dispose() } else { [System.Threading.Thread]::Sleep(2) }
        }
        $ended = @(Get-UninstallProcesses | ForEach-Object { $_.Kill(); $_.ProcessName })
        [void](Wait-Until 20 { @(Get-UninstallProcesses).Count -eq 0 })
        $there = Test-Path -LiteralPath $KeptKey
        $script:facts.brokenAt = [math]::Round($clock.Elapsed.TotalSeconds, 2)
        Add-Check 'the uninstall is broken off while the settings have their other name' ($aside -and $there -and -not (Test-Path -LiteralPath $AppKey)) "$($script:facts.brokenAt) s after it began; ended: $($ended -join ', '); the other key: $there, $(@(Get-SettingLines $KeptKey).Count) value(s); the program's files still there: $(@(Get-SetupFiles 'broken').Count)"
        $ran = Invoke-SetupAsAPerson (Join-Path $Dir $config.candidateFile) 'candidate-setup'
        Add-Check 'the candidate''s setup, run after that, ends by itself' $ran.Ok $ran.Text
        $after = @(Get-SettingLines $AppKey)
        [System.IO.File]::WriteAllLines((Join-Path $results 'settings-before-broken.txt'), $before)
        [System.IO.File]::WriteAllLines((Join-Path $results 'settings-after-broken.txt'), $after)
        $lost = @(Get-SettingsLost $before $after)
        Add-Check 'all settings are back under their own name, and the other key is gone' ($lost.Count -eq 0 -and $after.Count -gt 0 -and -not (Test-Path -LiteralPath $KeptKey)) "$($before.Count) value(s) before, $($after.Count) after, gone or changed: $($lost -join '; ')"
        if ($config.aiApps) { $e = Get-AppEntries 'after-broken'; Add-Check 'the AI apps have OutlookAI again' ((Test-ClaudeEntry $e.Claude ($config.claudeCode -eq 'on')) -and $e.Codex.command -eq $ServerExe -and $e.Others) $e.Text }
    }

    if ($Phase -eq 'FreshInstall') {
        # The candidate on a PC that never had OutlookAI, and that has no AI app.
        $ran = Invoke-SetupAsAPerson (Join-Path $Dir $config.candidateFile) 'candidate-setup'
        Add-Check 'the candidate''s own setup, double-clicked, ends by itself' $ran.Ok $ran.Text
        Add-Check 'its one page names the Windows user it installs for' ($ran.Said -match "OutlookAI is installed for the Windows user $([regex]::Escape($env:USERNAME))\.") $ran.Said
        $now = Get-InstalledState
        Add-Check "OutlookAI $($config.candidateVersion) is installed, its runtime too" ($now.version -eq $config.candidateVersion -and @($now.privateRuntimes) -contains $config.runtimeVersion) "registered $($now.version), runtime $(@($now.privateRuntimes) -join ', ')"
        $o = Start-OutlookAsAPerson -AnswerTrust
        Add-Check 'Outlook opens with it' ($null -ne $o.Window) "$($o.Seconds) s; it asked: $($o.Asked -join ', ')"
        $s = Open-Settings
        if ($s) {
            [void](Select-SettingsPage $s 'Mail server in the AI apps')
            [void](Wait-Until 60 { Test-AppsSettled $s })
            Move-PointerAway
            Save-Picture 'no-ai-app-settings'
            $texts = @(Get-Texts $s)
            [System.IO.File]::WriteAllLines((Join-Path $results 'no-ai-app-texts.txt'), $texts)
            $switches = @(Get-AppSwitches $s)
            Add-Check 'OutlookAI Settings says of each AI app that it is not on this PC' ($switches.Count -ge 2 -and @($switches | Where-Object { $_.Text -notlike '*(not on this PC)' }).Count -eq 0) "$((@($switches | ForEach-Object { $_.Text })) -join '; ')"
            [OaiRehearsalDesk]::Close($s.Handle)
        }
        else { Save-Picture 'no-settings'; Add-Check 'OutlookAI Settings opens' $false 'no window' }
        $mail = Open-NewMail
        if ($mail) {
            [void](Set-CursorInBox (Find-Control $mail '' 'WindowsForms10.EDIT*'))
            [System.Windows.Forms.SendKeys]::SendWait($Instruction)
            [OaiRehearsalDesk]::ClickOn((Find-Control $mail 'Draft new email'))
            Move-PointerAway
            Start-Sleep -Seconds 2
            [void](Wait-Until 60 { -not (Find-Control $mail 'Stop') })
            Save-Picture 'no-claude-code-pane'
            $said = @(Get-Texts $mail | Where-Object { $_ -match 'Claude' })
            Add-Check 'the pane says that Claude Code is not here' ($said.Count -gt 0) ($said -join ' | ')
            Add-ErrorCheck $mail 'with no Claude Code'
            Close-WithoutSaving $mail
        }
        $c = Close-OutlookAsAPerson
        Add-Check 'Outlook ends' $c.Closed "$($c.Seconds) s $($c.Left)"
        Set-PersonsChoices
        Test-Uninstall 'fresh'
    }

    if ($Phase -eq 'RuntimeLater') {
        # The runtime did not come with the update. Outlook, OutlookAI Settings and an agent without it.
        if (-not (Get-ExplorerWindow)) { $o = Start-OutlookAsAPerson; Add-Check 'Outlook opens without the runtime, and asks nothing' ($null -ne $o.Window -and @($o.Asked).Count -eq 0) "$($o.Seconds) s; it asked: $($o.Asked -join ', ')" }
        $s = Open-Settings
        if ($s) {
            [void](Select-SettingsPage $s 'Mail server in the AI apps')
            [void](Wait-Until 60 { Test-AppsSettled $s })
            Move-PointerAway
            Save-Picture 'settings-without-the-runtime'
            $texts = @(Get-Texts $s)
            [System.IO.File]::WriteAllLines((Join-Path $results 'settings-without-the-runtime.txt'), $texts)
            $said = @($texts | Where-Object { $_ -match '\.NET \d+ runtime' })
            Add-Check 'OutlookAI Settings says that the runtime is missing' ($said.Count -gt 0) ($said -join ' | ')
            [OaiRehearsalDesk]::Close($s.Handle)
        }
        else { Save-Picture 'no-settings'; Add-Check 'OutlookAI Settings opens' $false 'no window' }
        $h = Get-ServerHealth 'without-the-runtime'
        Note "an agent's mail server without the runtime: $($h.Text)"
        $script:facts.serverWithout = $h.Text
        $e = $null
        if ($config.aiApps) { $e = Get-AppEntries 'without-the-runtime'; Note $e.Text; $script:facts.appsWithout = $e.Text }
        $c = Close-OutlookAsAPerson
        Add-Check 'Outlook ends' $c.Closed "$($c.Seconds) s $($c.Left)"
        if ($config.runtime -eq 'stalls') {
            # Outlook asks for the runtime itself at this start, and the download stops half-way again: a person sees nothing
            # of that, and can close Outlook meanwhile.
            $stalls = @(Read-ServerLog | Where-Object { "$($_.status)" -eq 'STALLED' }).Count
            $o = Start-OutlookAsAPerson
            $asking = Wait-Until 90 { @(Read-ServerLog | Where-Object { "$($_.status)" -eq 'STALLED' }).Count -gt $stalls }
            $c = Close-OutlookAsAPerson
            Add-Check 'Outlook opens and ends while its own download of the runtime hangs' ($null -ne $o.Window -and [bool]$asking -and $c.Closed) "window after $($o.Seconds) s; it asked for the runtime: $([bool]$asking); ended in $($c.Seconds) s $($c.Left); the runtime's helper still runs: $(@(Get-Process -Name 'OutlookAI.RuntimeSetup' -ErrorAction SilentlyContinue).Count)"
        }
        # From now on the runtime can be had, and nobody does anything but start Outlook, once more.
        $asked = @(Read-ServerLog | Where-Object { $_.host -eq 'builds.dotnet.microsoft.com' }).Count
        [System.IO.File]::WriteAllText($runtimeSwitch, 'served')
        $o = Start-OutlookAsAPerson
        Add-Check 'Outlook opens again, with nothing asked' ($null -ne $o.Window -and @($o.Asked).Count -eq 0) "$($o.Seconds) s; it asked: $($o.Asked -join ', ')"
        $clock = [System.Diagnostics.Stopwatch]::StartNew()
        $there = Wait-Until 360 { @((Get-InstalledState).privateRuntimes) -contains $config.runtimeVersion }
        $new = @(Read-ServerLog | Where-Object { $_.host -eq 'builds.dotnet.microsoft.com' } | Select-Object -Skip $asked)
        Add-Check 'and no window shows meanwhile' ($script:flashes.Count -eq 0) "$($script:flashes -join ', ')"
        [void](Wait-Until 30 { @(Get-Process -Name 'OutlookAI.RuntimeSetup' -ErrorAction SilentlyContinue).Count -eq 0 })
        $folders = @(Get-ChildItem -LiteralPath (Join-Path $env:LOCALAPPDATA 'OutlookAI') -Directory -Filter 'dotnet*' -ErrorAction SilentlyContinue | ForEach-Object { $_.Name })
        Add-Check 'there is one runtime folder, and nothing half-done beside it' (($folders -join ',') -eq 'dotnet') ($folders -join ', ')
        Add-Check 'the runtime comes by itself, with nobody doing anything' ([bool]$there) "$([int]$clock.Elapsed.TotalSeconds) s after Outlook stood there; asked of Microsoft since: $((@($new | ForEach-Object { "$($_.status) $($_.bytes) bytes" })) -join '; ')"
        [void](Wait-Until 60 { try { -not $config.aiApps -or (Get-AppEntries 'with-the-runtime').Codex.command -eq $ServerExe } catch { $false } })
        $h = Get-ServerHealth 'with-the-runtime'
        Add-Check 'and the mail server answers an agent' $h.Ok $h.Text
        if ($config.aiApps) {
            $e = Get-AppEntries 'with-the-runtime'
            Add-Check 'and it is registered in the AI apps' ((Test-ClaudeEntry $e.Claude ($config.claudeCode -eq 'on')) -and $e.Codex.command -eq $ServerExe -and $e.Others) $e.Text
            Add-OldCopyCheck ($config.claudeCode -eq 'on')
        }
        $f = Join-Path $env:LOCALAPPDATA 'OutlookAI\dotnet-setup.log'
        if (Test-Path -LiteralPath $f) { Copy-Item -LiteralPath $f -Destination (Join-Path $results 'dotnet-setup-later.log') -Force }
        Save-Picture 'later'
        $c = Close-OutlookAsAPerson
        Add-Check 'Outlook ends then too' $c.Closed "$($c.Seconds) s $($c.Left)"
    }

    Invoke-PracticePhase
}
catch {
    Save-Picture 'the-phase-threw'
    Add-Check 'the phase ran to its end' $false "$($_.Exception.Message) at $(Split-Path -Leaf ([string]$_.InvocationInfo.ScriptName)) line $($_.InvocationInfo.ScriptLineNumber)"
}
Complete-Phase
