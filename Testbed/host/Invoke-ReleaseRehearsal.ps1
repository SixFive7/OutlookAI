# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    Rehearses a release on a test guest in one call: the released version, installed on a guest that never had
    OutlookAI, updates itself to the release candidate. Then the new version's Settings button and a request
    from its AI pane, with a stand-in for Claude. It makes pictures of each.

.DESCRIPTION
    Every installed copy reaches a release through its own updater, and that updater is the last release's. No
    test of the current code covers it, so this runs it the way a person meets it, on one of the unindexed
    Outlook guests, and says PASS or FAIL.

    Give it the signed installer that a dry run of the release script made (Tools/Publish-Release.ps1 without
    -Execute): .work\release\v<version>\OutlookAI-v<version>.exe, with its release-notes.md beside it. Nothing
    is published, and the candidate is only read.

      1. CHECK   the candidate: the four-part version in its name, higher than the latest release's, the
                 certificate OutlookAI.csproj pins, and the updater's limit of 50 MB.
      2. GATHER  the latest release from GitHub, checked against the digest GitHub publishes; Microsoft's .NET
                 runtime package, checked against the SHA-512 the product pins; GitHub's own "latest release"
                 answer, with the candidate in the release's place; and the stand-in for Claude Code, from the
                 live pane tests' own classes (T2/ClaudeCliStandIn.cs, T1/ClaudeRequestTests.cs) in the
                 checkout the candidate was built in. Downloads are kept in .work\media.
      3. WAIT    its turn, as the runners do: the pause switch, the load of this PC, the testbed's queue, a
                 lease. It holds nothing while it waits.
      4. RUN     for each case the guest's frozen checkpoint, the files, and then
                 Testbed/guest/Measure-ReleaseRehearsal.ps1 phase by phase. The results are fetched after each
                 phase.
      5. REST    however it ends: the checkpoint restored, the guest saved, the lease released.

    The guest has no network: a server on it answers for GitHub and Microsoft. Docs/live-tier-on-the-vm.md
    section 4.19 says what that leaves unproven.

    EXIT CODES: 0 PASS; 1 FAIL, a check did not hold; 3 no check failed, and it did not come to its end (the
    guest, the queue, PowerShell Direct, the limit); 4 refused. summary.txt in the run's folder has every check; summary.json there is what a release reads.

.PARAMETER Candidate
    The signed installer, OutlookAI-v<a.b.c.d>.exe.

.PARAMETER VMName
    One guest instead of the first unindexed one that is free.

.PARAMETER NoAgent
    Leaves out the mail server of an AI app, which otherwise is connected to Outlook when Outlook is closed.

.PARAMETER AiApps
    A folder with claude.exe and codex.exe, copies of the two programs and nothing else: no login goes into a
    guest. With them the run also says what stands in their settings after the update, after a click on a switch
    in OutlookAI Settings and after the uninstall. Default: .work\media\ai-apps when it is there. Without one the
    guest has no AI app, and the run says so.

.PARAMETER ClaudeCodeOff
    The person had told the released version not to register in Claude Code. Without this switch Claude Code has
    the entry the released version writes.

.PARAMETER Cases
    Some of the cases instead of all, in the order given:
      Update           the whole path of an update, the new version's Settings, pane and AI apps, its uninstall
                       and an install after that
      BrokenUninstall  an uninstall ended half-way, made good by the next setup
      FreshInstall     the candidate on a PC that never had OutlookAI and has no AI app, and its uninstall
      AbortedUpdate    an update that finds a file in use and is taken up again at the next start of Outlook, and
                       one that finds a mail server that runs as administrator; a setup that is cancelled while it
                       writes its files, and one that is ended by force and run again; a message that nobody
                       answers; an Outlook opened while the files are not there; and an uninstall while Outlook is
                       open, and one beside such a mail server
      RuntimeRefused   the update while Microsoft's .NET runtime cannot be had, and what the next start does
      RuntimeStalls    the update while that download stops half-way: as long as setup's own limit
      NewUpdater       with -Next: the candidate's own updater, which has to bring every later release, installs -Next once
                       Outlook has closed
      CutOffUpdate     with -Next: the same on a PC that is shut down with Outlook open, so that the update installs at the
                       next start of Outlook, beside it
      PaneOnly         only when it is named here: the pane of the candidate at each scale, about five minutes
      NoCertificate    only when it is named here: what Outlook does with an OutlookAI whose certificate could not
                       be installed

    And the practice cases, only when they are named too (Testbed/guest/RehearsalPractice.ps1 says what each phase does):
      OpenChat         chats of Claude Code that are open across the update from the release to the candidate, and the
                       next question in each
      NextUpdate       the candidate updating itself to -Next: chats of Claude Code and Codex open across it, an older .NET
                       runtime replaced, an update refused and taken up again; chats and servers that start while setup
                       copies, and two setups at once
      BusyPc           the same two versions: a download on a full disk, setup while Outlook has mails being written, a window
                       that waits for an answer, or runs as administrator, and setup on a full disk
      OtherPc          the candidate on a PC that has .NET 11 for every user, and for a Windows user whose folder has an
                       apostrophe in its name

.PARAMETER Next
    The signed installer of a version after the candidate, so that the candidate's own updater has something to find: a second
    dry run of the same commit with a higher -VersionBump makes it. NewUpdater, CutOffUpdate, NextUpdate and BusyPc need it.
    Without it a run leaves out the first two, and says so.

.PARAMETER LimitMinutes
    How long the cases may take together, from the first restore on. No phase starts after it, and one that runs
    is ended at it.

.PARAMETER QueueTimeoutMinutes
    How long it may wait for a guest.

.PARAMETER CredentialRepoRoot
    The checkout with the guest's gitignored credential file. Default: the main checkout of this repository.

.PARAMETER Execute
    Run it on the guest. Without it the script checks and gathers, says what it would do and touches no guest.

.PARAMETER SelfTest
    Tests the decisions, and what this script reads from other files of the repository. No guest, no network.

.EXAMPLE
    pwsh -File Testbed/host/Invoke-ReleaseRehearsal.ps1 -Candidate .work\release\v3.2.0.1900\OutlookAI-v3.2.0.1900.exe -Next .work\release\v3.3.0.1900\OutlookAI-v3.3.0.1900.exe -Execute
#>
[CmdletBinding()]
param(
    [string] $Candidate,
    [string] $VMName,
    [switch] $NoAgent,
    [string] $AiApps,
    [switch] $ClaudeCodeOff,
    [string[]] $Cases,
    [string] $Next,
    [int]    $LimitMinutes = 240,
    [int]    $QueueTimeoutMinutes = 480,
    [string] $CredentialRepoRoot,
    [switch] $Execute,
    [switch] $SelfTest
)

$ErrorActionPreference = 'Stop'
# It brings the pools, the leases and ScriptHelpers.ps1 with it.
. (Join-Path $PSScriptRoot 'TestbedLoad.ps1')
. (Join-Path $PSScriptRoot 'TestbedMedia.ps1')

$Repository = 'SixFive7/OutlookAI'
$GuestDir = 'C:\OutlookAI-Q5\release-rehearsal'
$LeaseReasonPrefix = 'Invoke-ReleaseRehearsal'
$ExitCodes = [ordered]@{ PASS = 0; FAIL = 1; INFRA = 3; REFUSED = 4 }
# Each case runs on the restored guest: its phases, what the guest's stand-in for Microsoft does with the .NET
# runtime, and whether the AI apps are there. Extra: it runs only when -Cases names it. Later: the installed
# version is the candidate, and -Next is what its updater finds.
$AllCases = [ordered]@{
    Update          = @{ Phases = @('Prepare', 'Install', 'FirstStart', 'Update', 'SecondStart', 'Pane', 'QuickPane', 'Scaled', 'Uninstall', 'InstallAgain'); Runtime = 'served'; Apps = $true }
    BrokenUninstall = @{ Phases = @('Prepare', 'Install', 'FirstStart', 'Update', 'BrokenUninstall'); Runtime = 'served'; Apps = $true }
    FreshInstall    = @{ Phases = @('Prepare', 'FreshInstall'); Runtime = 'served'; Apps = $false }
    AbortedUpdate   = @{ Phases = @('Prepare', 'Install', 'FirstStart', 'HeldUpdate', 'Update', 'AbortedSetup', 'LeftAlone', 'EmptyMoment', 'OpenUninstall'); Runtime = 'served'; Apps = $true }
    RuntimeRefused  = @{ Phases = @('Prepare', 'Install', 'FirstStart', 'Update', 'RuntimeLater'); Runtime = 'refused'; Apps = $true }
    RuntimeStalls   = @{ Phases = @('Prepare', 'Install', 'FirstStart', 'UpdateStalls', 'RuntimeLater'); Runtime = 'stalls'; Apps = $true }
    NewUpdater      = @{ Phases = @('Prepare', 'Install', 'OwnUpdate'); Runtime = 'served'; Apps = $false; Later = $true }
    CutOffUpdate    = @{ Phases = @('Prepare', 'Install', 'CutOffUpdate'); Runtime = 'served'; Apps = $false; Later = $true }
    # The pane alone, for a repair of it. The case Update has all of it.
    PaneOnly        = @{ Phases = @('Prepare', 'InstallCandidate', 'Scaled'); Runtime = 'served'; Apps = $true; Extra = $true }
    # What setup's message about a certificate it cannot install says of Outlook.
    NoCertificate   = @{ Phases = @('Prepare', 'NoCertificate'); Runtime = 'served'; Apps = $false; Extra = $true }
    # The practice cases.
    OpenChat        = @{ Phases = @('Prepare', 'PracticeGround', 'Install', 'FirstStart', 'ChatUpdate'); Runtime = 'served'; Apps = $true; Extra = $true }
    NextUpdate      = @{ Phases = @('Prepare', 'PracticeGround', 'Install', 'NextReady', 'KeptInstaller', 'ChatUpdate', 'Meanwhile'); Runtime = 'served'; Apps = $true; Extra = $true; Later = $true }
    BusyPc          = @{ Phases = @('Prepare', 'PracticeGround', 'Install', 'FullDiskUpdate', 'BusyOutlook', 'FullDisk'); Runtime = 'served'; Apps = $false; Extra = $true; Later = $true }
    OtherPc         = @{ Phases = @('Prepare', 'PracticeGround', 'MachineRuntime', 'OtherUser'); Runtime = 'refused'; Apps = $true; Extra = $true }
}
$ElevatedPhases = @('Prepare', 'PracticeGround')
$PhaseTimeoutSeconds = 1500
# The runtime before the one the product pins, as Microsoft publishes it (builds.dotnet.microsoft.com, release-metadata/11.0).
$OlderRuntime = @{ Version = '11.0.0'; Sha512 = '48d200527a30d2b21e361d1e91c9b71df736e7da76383d7f7b4e4102a1bc78d1e4690c6540f308598ed036ca30e92de90ac80628f4ca498c55e826d86b1fe313' }
$InstallerCapBytes = 50MB

# =================================================================================================
# Pure decisions
# =================================================================================================

# The version in an installer's file name, or '' when it is not a release's name.
function Get-InstallerVersion([string] $Path) {
    $m = [regex]::Match([System.IO.Path]::GetFileName($Path), '^OutlookAI-v(\d+\.\d+\.\d+\.\d+)\.exe$')
    if ($m.Success) { return $m.Groups[1].Value }
    return ''
}

# The checkout whose release dry run made this candidate, by where it lies - <checkout>\.work\release\v<version> -
# or $Own when it lies elsewhere. What belongs to the candidate's own code is taken from there.
function Get-CandidateCheckout([string] $Path, [string] $Own) {
    $m = [regex]::Match($Path, '^(.+)\\\.work\\release\\[^\\]+\\[^\\]+$')
    if ($m.Success) { return $m.Groups[1].Value }
    return $Own
}

# Whether the updater offers -New to a machine that has -Old: it compares the first three parts alone.
function Test-UpdaterOffers([string] $New, [string] $Old) {
    $n = [version]$New
    $o = [version]$Old
    return ((New-Object System.Version($n.Major, $n.Minor, $n.Build)) -gt (New-Object System.Version($o.Major, $o.Minor, $o.Build)))
}

# GitHub's answer for the latest release, with the candidate in the release's place. Everything GitHub sends stays,
# but for the tag, the name, the notes, the dates and the one installer.
function ConvertTo-CandidateRelease {
    param([string] $Json, [string] $Version, [string] $Notes, [long] $Length, [string] $Sha256, [string] $NowUtc)
    $r = $Json | ConvertFrom-Json
    $tag = "v$Version"
    $was = [string]$r.tag_name
    $asset = @($r.assets | Where-Object { $_.name -eq "OutlookAI-$was.exe" })[0]
    if (-not $asset) { throw "the latest release, $was, has no OutlookAI-$was.exe" }
    $r.html_url = ([string]$r.html_url).Replace($was, $tag)
    $r.tag_name = $tag
    $r.name = $tag
    $r.body = $Notes
    foreach ($d in @('created_at', 'updated_at', 'published_at')) { if ($r.PSObject.Properties.Name -contains $d) { $r.$d = $NowUtc } }
    $asset.name = "OutlookAI-$tag.exe"
    $asset.size = $Length
    $asset.digest = "sha256:$Sha256"
    $asset.browser_download_url = "https://github.com/$Repository/releases/download/$tag/OutlookAI-$tag.exe"
    $r.assets = @($asset)
    return ($r | ConvertTo-Json -Depth 20 -Compress)
}

# The source of the stand-in for Claude Code, from the two raw strings the live pane tests compile it from. Each %NAME%
# in it becomes the file or word standin-name.
function Get-ClaudeStandInSource([string] $Tests) {
    $source = ''
    foreach ($s in @(@('T2\ClaudeCliStandIn.cs', 'Source'), @('T1\ClaudeRequestTests.cs', 'Talk'))) {
        $m = [regex]::Match((Get-TypeSource (Join-Path $Tests $s[0])), "(?s) const string $($s[1]) = `"`"`"\r?\n(.*?)\r?\n\s*`"`"`";")
        if (-not $m.Success) { throw "$($s[0]) holds the stand-in's source in another way than this script knows." }
        $source += $m.Groups[1].Value + "`r`n"
    }
    foreach ($name in @('SIGNATURE', 'BODY', 'MESSAGE')) { if (-not $source.Contains("%$name%")) { throw "the stand-in's source no longer has %$name%." } }
    return [regex]::Replace($source, '%([A-Z]+)%', { param($x) 'standin-' + $x.Groups[1].Value.ToLowerInvariant() })
}

# The .NET runtime package setup downloads, from the product's own pins.
function Get-RuntimePin([string] $RuntimeClass, [string] $PackageClass) {
    $version = [regex]::Match($RuntimeClass, 'const string Version = "([^"]+)"').Groups[1].Value
    $sha = [regex]::Match($PackageClass, 'const string PinnedSha512 = "([0-9a-f]{128})"').Groups[1].Value
    $length = [regex]::Match($PackageClass, 'const long PinnedLength = (\d+)').Groups[1].Value
    if (-not $version -or -not $sha -or -not $length) { throw 'the pins of the .NET runtime package are not where this script reads them (ServerDotnetRuntime.cs, PrivateRuntime.cs).' }
    # How long setup's helper waits when nothing comes: its limit on silence, or else the one on the whole, or else 20 minutes.
    $limit = 1200
    foreach ($name in @('RunTimeout', 'SilenceLimit')) {
        $m = [regex]::Match($PackageClass, "$name = TimeSpan\.From(Minutes|Seconds)\((\d+)\)")
        if ($m.Success) { $limit = [int]$m.Groups[2].Value; if ($m.Groups[1].Value -eq 'Minutes') { $limit *= 60 } }
    }
    return [pscustomobject]@{ LimitSeconds = $limit; Version = $version; Sha512 = $sha; Length = [long]$length; File = "dotnet-runtime-$version-win-x64.zip"; Path = "/dotnet/Runtime/$version/dotnet-runtime-$version-win-x64.zip" }
}

# The verdict, from the phases that ran and whether the run came to its end. A check that did not hold is a FAIL, also
# when the run stopped after it. A run with no phase at all showed nothing.
function Get-RehearsalVerdict([object[]] $Done, [bool] $Ended) {
    $phases = @($Done | Where-Object { $null -ne $_ })
    if (@($phases | Where-Object { -not $_.Ok }).Count -gt 0) { return 'FAIL' }
    if ($Ended -and $phases.Count -gt 0) { return 'PASS' }
    return 'INFRA'
}

# Why these cases cannot be run, or ''. Each has its own folder of results, so one named twice would find the first's there.
function Get-CasesRefusal([string[]] $Names) {
    if (@($Names).Count -eq 0) { return '-Cases names no case.' }
    foreach ($c in $Names) { if (-not $AllCases.Contains($c)) { return "-Cases knows $($AllCases.Keys -join ', '), not '$c'." } }
    $twice = @($Names | Group-Object | Where-Object { $_.Count -gt 1 })
    if ($twice.Count -gt 0) { return "-Cases names $($twice[0].Name) more than once." }
    return ''
}

# What a release reads of a run (Tools/Publish-Release.ps1). Narrowed: a case of an ordinary run was left out.
# Revision.sha is the commit the candidate was built from, or '' when no release.json stands beside it.
function New-RehearsalRecord {
    param([string] $RunId, [string] $Verdict, [string] $Why, [string] $Guest, [object] $Installer, [string[]] $Cases, [string] $Results)
    $leftOut = @($AllCases.Keys | Where-Object { -not $AllCases[$_].Extra -and $Cases -notcontains $_ })
    return [ordered]@{
        runId = $RunId; verdict = $Verdict; why = $Why; exitCode = $ExitCodes[$Verdict]; guest = $Guest
        revision = [ordered]@{ sha = $Installer.Commit }
        candidate = [ordered]@{ version = $Installer.Version; sha256 = $Installer.Sha256 }
        cases = @($Cases); narrowed = ($leftOut.Count -gt 0); results = $Results
    }
}

# What a phase runs on the guest, in the run's session. An elevated phase is a process of its own, ended at the limit;
# the others are a task in session 1, where Register-InteractiveTask.ps1 keeps the limit.
$PhaseCall = {
    param($Dir, $Command, $Elevated, $Timeout, $LogStem)
    $ErrorActionPreference = 'Continue'
    Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass -Force
    if ($Elevated) {
        . (Join-Path $Dir 'ScriptHelpers.ps1')
        $r = Invoke-Logged -FilePath (Join-Path $PSHOME 'powershell.exe') -ArgumentList @('-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-Command', "`"$Command; exit `$LASTEXITCODE`"") -LogStem $LogStem -TimeoutMinutes ([int][Math]::Ceiling($Timeout / 60))
        Get-Content -LiteralPath $r.Out, $r.Err | Out-String -Width 400
        if ($r.TimedOut) { "ENDED: it was still running after $Timeout s" }
    }
    else { try { & (Join-Path $Dir 'Register-InteractiveTask.ps1') -Script $Command -TimeoutSeconds $Timeout -RunLevel Limited *>&1 | Out-String -Width 400 } catch { "GUEST-CALL-THREW: $($_.Exception.Message)" } }
}

function Get-PhaseCommand([string] $Phase) { return "& '$GuestDir\Measure-ReleaseRehearsal.ps1' -Phase $Phase -Dir '$GuestDir' -Execute" }

function Invoke-SelfTest {
    Start-SelfTest
    Assert-SelfTestEqual 'a release''s installer names its version' '3.2.0.1900' (Get-InstallerVersion 'C:\x\OutlookAI-v3.2.0.1900.exe')
    Assert-SelfTestEqual 'another file does not' '' (Get-InstallerVersion 'C:\x\OutlookAI-3.2.0.exe')
    Assert-SelfTestEqual 'a dry run''s installer belongs to the checkout it lies in' 'C:\repo\wt' (Get-CandidateCheckout 'C:\repo\wt\.work\release\v3.2.0.1900\OutlookAI-v3.2.0.1900.exe' 'C:\own')
    Assert-SelfTestEqual 'one that was copied out belongs to this one' 'C:\own' (Get-CandidateCheckout 'C:\x\OutlookAI-v3.2.0.1900.exe' 'C:\own')
    Assert-SelfTestTrue 'the updater goes by three parts' ((Test-UpdaterOffers '3.2.0.1' '3.1.0.325') -and -not (Test-UpdaterOffers '3.1.0.900' '3.1.0.325') -and (Test-UpdaterOffers '3.10.0.1' '3.9.0.1'))

    $github = '{"html_url":"https://github.com/a/b/releases/tag/v3.1.0.325","tag_name":"v3.1.0.325","name":"v3.1.0.325","created_at":"2026-01-01T00:00:00Z","draft":false,"assets":[{"name":"notes.txt"},{"name":"OutlookAI-v3.1.0.325.exe","size":1,"digest":"sha256:x","browser_download_url":"https://github.com/x","content_type":"application/x-msdownload"}],"body":"old"}'
    $r = (ConvertTo-CandidateRelease -Json $github -Version '3.2.0.9' -Notes 'new' -Length 7 -Sha256 'ab' -NowUtc '2026-12-28T00:00:00Z') | ConvertFrom-Json
    Assert-SelfTestTrue 'the candidate stands in the release''s place' ($r.tag_name -eq 'v3.2.0.9' -and $r.body -eq 'new' -and $r.html_url.EndsWith('/v3.2.0.9'))
    Assert-SelfTestTrue 'its one installer is the candidate, everything else GitHub''s' (@($r.assets).Count -eq 1 -and $r.assets[0].name -eq 'OutlookAI-v3.2.0.9.exe' -and $r.assets[0].size -eq 7 -and $r.assets[0].digest -eq 'sha256:ab' -and $r.assets[0].browser_download_url -eq 'https://github.com/SixFive7/OutlookAI/releases/download/v3.2.0.9/OutlookAI-v3.2.0.9.exe' -and $r.assets[0].content_type -eq 'application/x-msdownload' -and $r.draft -eq $false)

    $repoRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
    $source = Get-ClaudeStandInSource (Join-Path $repoRoot 'McpServer\OutlookAI.McpServer.Tests')
    Assert-SelfTestTrue 'the pane tests'' stand-in is found, every place filled in' ($source.Contains('static int Main') -and $source.Contains('class Talk') -and $source.Contains('"standin-body"') -and $source.Contains('"standin-message"') -and -not [regex]::IsMatch($source, '%[A-Z]+%'))
    $guest = [System.IO.File]::ReadAllText((Join-Path $PSScriptRoot '..\guest\Measure-ReleaseRehearsal.ps1'))
    foreach ($f in @('standin-body', 'standin-signature', 'standin-message*')) { Assert-SelfTestTrue "the guest script names $f too" $guest.Contains("'$f'") }
    $practice = [System.IO.File]::ReadAllText((Join-Path $PSScriptRoot '..\guest\RehearsalPractice.ps1'))
    foreach ($p in @($AllCases.Values | ForEach-Object { $_.Phases } | Select-Object -Unique)) { Assert-SelfTestTrue "the guest script has the phase $p" ($guest.Contains("`$Phase -eq '$p'") -or $practice.Contains("function Invoke-$p {")) }
    foreach ($c in $AllCases.Keys) { Assert-SelfTestTrue "the case $c prepares the guest first, and names an answer the stand-in knows" ($AllCases[$c].Phases[0] -eq 'Prepare' -and @('served', 'refused', 'stalls') -contains $AllCases[$c].Runtime) }
    $pin = Get-RuntimePin (Get-TypeSource (Join-Path $repoRoot 'McpServer\OutlookAI.Core.AddIn\ServerDotnetRuntime.cs')) (Get-TypeSource (Join-Path $repoRoot 'McpServer\OutlookAI.RuntimeSetup\PrivateRuntime.cs'))
    Assert-SelfTestTrue 'the runtime package''s pins are read from the product' ($pin.Version -match '^\d+\.\d+\.\d+$' -and $pin.Length -gt 1MB -and $pin.LimitSeconds -ge 60 -and $pin.Path.EndsWith($pin.File))

    $held = [pscustomobject]@{ Ok = $true }
    $failed = [pscustomobject]@{ Ok = $false }
    Assert-SelfTestEqual 'every check held and the run came to its end' 'PASS' (Get-RehearsalVerdict @($held, $held) $true)
    Assert-SelfTestEqual 'one did not, and it came to its end or stopped after that' 'FAIL FAIL' "$(Get-RehearsalVerdict @($held, $failed) $true) $(Get-RehearsalVerdict @($held, $failed) $false)"
    Assert-SelfTestEqual 'it stopped with no check failed, or before the first' 'INFRA INFRA' "$(Get-RehearsalVerdict @($held) $false) $(Get-RehearsalVerdict @() $false)"
    Assert-SelfTestEqual 'and one that came to its end with no phase at all is no PASS' 'INFRA' (Get-RehearsalVerdict @() $true)
    Assert-SelfTestEqual 'no case, one this does not know and one named twice are refused, in any case of letters' '-Cases names no case.|True|-Cases names FreshInstall more than once.|' "$(Get-CasesRefusal @())|$((Get-CasesRefusal @('FreshInstal')).EndsWith("not 'FreshInstal'."))|$(Get-CasesRefusal @('FreshInstall', 'Update', 'freshinstall'))|$(Get-CasesRefusal @('FreshInstall', 'Update'))"
    $ownText = [System.IO.File]::ReadAllText($PSCommandPath)
    $restText = $ownText.Substring($ownText.LastIndexOf("`nfinally {"))
    $heldAt = $restText.IndexOf('Set-TestbedLease.ps1'') -VMName $guest -Minutes 30 -Reason $reason')
    $restAt = $restText.IndexOf('if ($mine -and $touched) {')
    Assert-SelfTestTrue 'the guest is put at rest, and its lease given back, only while this run still has it' ($heldAt -gt 0 -and $restAt -gt $heldAt -and $restText.IndexOf('Restore-TestbedCheckpoint') -gt $restAt -and $restText.IndexOf('if ($mine) { & (Join-Path $PSScriptRoot ''Set-TestbedLease.ps1'') -VMName $guest -Release') -gt $restAt)

    $ordinary = @($AllCases.Keys | Where-Object { -not $AllCases[$_].Extra })
    $installer = [pscustomobject]@{ Version = '3.2.0.9'; Commit = 'c' * 40; Sha256 = 'AB' }
    $r = New-RehearsalRecord -RunId 'r' -Verdict 'PASS' -Why '' -Guest 'g' -Installer $installer -Cases $ordinary -Results 'C:\r' | ConvertTo-Json -Depth 5 | ConvertFrom-Json
    Assert-SelfTestEqual 'the record of a whole run has the candidate''s commit, and is not narrowed' "PASS $('c' * 40) False C:\r" "$($r.verdict) $($r.revision.sha) $($r.narrowed) $($r.results)"
    Assert-SelfTestEqual 'one that left an ordinary case out is' $true (New-RehearsalRecord -RunId 'r' -Verdict 'PASS' -Installer $installer -Cases @($ordinary | Select-Object -Skip 1)).narrowed

    $phaseScratch = Join-Path ([System.IO.Path]::GetTempPath()) ('rehearsal-phase-' + [guid]::NewGuid().ToString('N'))
    [void](New-Item -ItemType Directory -Path $phaseScratch)
    try {
        $guestScripts = Join-Path $PSScriptRoot '..\guest'
        # ps51-native-stderr-ok: a script block, which hands its one program to Invoke-Logged
        Assert-SelfTestEqual 'an elevated phase gives what it said' 'said' ((& $PhaseCall $guestScripts "'said'" $true 60 (Join-Path $phaseScratch 'a') | Out-String).Trim())
        # ps51-native-stderr-ok: a script block, which hands its one program to Invoke-Logged
        Assert-SelfTestTrue 'and one that does not end is ended at its limit, which is said' ((& $PhaseCall $guestScripts 'Start-Sleep -Seconds 300' $true 0 (Join-Path $phaseScratch 'b') | Out-String).Contains('ENDED: it was still running after 0 s'))
    }
    finally { Start-Sleep -Milliseconds 300; Remove-Item -LiteralPath $phaseScratch -Recurse -Force -ErrorAction SilentlyContinue }

    $own = [System.IO.File]::ReadAllText($PSCommandPath)
    $runCode = $own.Substring($own.LastIndexOf('if ($SelfTest) { Invoke-SelfTest }'))
    Assert-SelfTestTrue 'a run waits for the gate and its turn before it takes a lease' ($runCode.IndexOf('Test-TestbedGate') -gt 0 -and $runCode.IndexOf('Test-TestbedGate') -lt $runCode.IndexOf('Get-TestbedQueueTurn') -and $runCode.IndexOf('Get-TestbedQueueTurn') -lt $runCode.IndexOf('Set-TestbedLease.ps1'))
    Assert-SelfTestTrue 'its start names the guest and its ticket, so it takes its place in the order' $runCode.Contains('Enter-TestbedStart -Look $look -Run $runId -VmName $name -Ticket $ticket')
    $pin = Get-RuntimePin 'const string Version = "1.2.3"' "const string PinnedSha512 = `"$('ab' * 64)`"; const long PinnedLength = 7; RunTimeout = TimeSpan.FromMinutes(20); SilenceLimit = TimeSpan.FromSeconds(90)"
    Assert-SelfTestEqual 'the limit on silence goes before the one on the whole' 90 $pin.LimitSeconds
    Assert-SelfTestTrue 'the guest is restored before each case, and at rest' (([regex]::Matches($runCode, 'Restore-TestbedCheckpoint -Name \$guest -Checkpoint \$checkpoint')).Count -eq 2 -and $runCode.IndexOf('foreach ($case in $Cases)') -lt $runCode.IndexOf('Restore-TestbedCheckpoint'))
    exit (Complete-SelfTest)
}
if ($SelfTest) { Invoke-SelfTest }

# =================================================================================================
# 1. Check, 2. gather: on this PC only, no guest.
# =================================================================================================
$repo = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
# An installer of a release dry run, held to what an installed updater holds it to, with its notes.
function Get-CheckedInstaller([string] $Path, [string] $Parameter) {
    if (-not $Path -or -not (Test-Path -LiteralPath $Path -PathType Leaf)) { Stop-Refused "-$Parameter is the signed installer of a release dry run: '$Path' is not a file." }
    $at = (Resolve-Path -LiteralPath $Path).ProviderPath
    $number = Get-InstallerVersion $at
    if (-not $number) { Stop-Refused "$(Split-Path -Leaf $at) is not named OutlookAI-v<a.b.c.d>.exe, as the release script names an installer." }
    $from = Get-CandidateCheckout $at $repo
    $bytes = (Get-Item -LiteralPath $at).Length
    if ($bytes -gt $InstallerCapBytes) { Stop-Refused "$at is $bytes bytes, over the 50 MB an installed updater accepts." }
    $pinned = [regex]::Match([System.IO.File]::ReadAllText((Join-Path $from 'OutlookAI.csproj')), '<ManifestCertificateThumbprint>([0-9A-Fa-f]{40})<').Groups[1].Value
    $signer = (Get-AuthenticodeSignature -LiteralPath $at).SignerCertificate
    if (-not $signer -or $signer.Thumbprint -ne $pinned) { Stop-Refused "$at is signed by '$(if ($signer) { $signer.Thumbprint })', not by the certificate OutlookAI.csproj pins, $pinned - an installed updater deletes it." }
    $text = "OutlookAI v$number"
    $file = Join-Path (Split-Path -Parent $at) 'release-notes.md'
    if (Test-Path -LiteralPath $file) { $text = [System.IO.File]::ReadAllText($file) }
    $commit = ''
    $record = Join-Path (Split-Path -Parent $at) 'release.json'
    if (Test-Path -LiteralPath $record) { $commit = [string]([System.IO.File]::ReadAllText($record) | ConvertFrom-Json).head }
    return [pscustomobject]@{ Path = $at; Version = $number; Commit = $commit; Tree = $from; Length = $bytes; Sha256 = (Get-FileHash -LiteralPath $at -Algorithm SHA256).Hash; Notes = $text }
}
$leftOut = @()
if (-not $Cases) {
    $ordinary = @($AllCases.Keys | Where-Object { -not $AllCases[$_].Extra })
    if (-not $Next) { $leftOut = @($ordinary | Where-Object { $AllCases[$_].Later }) }
    $Cases = @($ordinary | Where-Object { $leftOut -notcontains $_ })
}
$missing = "$($leftOut -join ', '): without -Next nothing shows that the candidate's own updater installs a later release"
$Cases = @(Split-CommaList $Cases)
$refusal = Get-CasesRefusal $Cases
if ($refusal) { Stop-Refused $refusal }
$new = Get-CheckedInstaller $Candidate 'Candidate'
$version = $new.Version
$tree = $new.Tree
$later = $null
if (@($Cases | Where-Object { $AllCases[$_].Later }).Count -gt 0) {
    $later = Get-CheckedInstaller $Next 'Next'
    if (-not (Test-UpdaterOffers $later.Version $version)) { Stop-Refused "an installed $version is not offered $($later.Version): its updater compares major.minor.build, and that is not higher." }
}
$candidates = @($TestbedPools['unindexed'])
if ($VMName) {
    if (@('indexed', 'unindexed') -notcontains (Get-TestbedPoolOf $VMName)) { Stop-Refused "'$VMName' is not an Outlook test guest (Testbed/host/TestbedPool.ps1)." }
    $candidates = @($VMName)
}
$sha = (@(Invoke-NativeCommand { & git -C $repo rev-parse HEAD 2>&1 }) | Out-String).Trim()
if ($LASTEXITCODE -ne 0) { Stop-Refused "$repo is not a git checkout: $sha" }
if (-not $CredentialRepoRoot) { $CredentialRepoRoot = Split-Path -Parent ([System.IO.Path]::GetFullPath((@(Invoke-NativeCommand { & git -C $repo rev-parse --path-format=absolute --git-common-dir 2>&1 }) | Out-String).Trim())) }

$json = (@(Invoke-NativeCommand { & gh api "repos/$Repository/releases/latest" 2>&1 }) -join "`n")
if ($LASTEXITCODE -ne 0) { Stop-Refused "GitHub did not give the latest release: $json" }
$latest = $json | ConvertFrom-Json
$released = ([string]$latest.tag_name).TrimStart('v')
$releasedFile = "OutlookAI-v$released.exe"
if (-not (Test-UpdaterOffers $version $released)) { Stop-Refused "an installed $released is not offered ${version}: its updater compares major.minor.build, and that is not higher." }

$media = Join-Path $repo '.work\media'
New-Item -ItemType Directory -Force -Path $media | Out-Null
# A download that is kept: fetched when it is not there, and refused when it is not what it should be.
function Get-Media([string] $File, [string] $Url, [string] $Hash) {
    try { return Get-VerifiedDownload -Path (Join-Path $media $File) -Url $Url -Hash $Hash }
    catch { Stop-Refused $_.Exception.Message }
}
$asset = @($latest.assets | Where-Object { $_.name -eq $releasedFile })[0]
if (-not $asset -or -not ([string]$asset.digest).StartsWith('sha256:')) { Stop-Refused "the release v$released has no $releasedFile with a sha256 digest." }
$releasedPath = Get-Media $releasedFile ([string]$asset.browser_download_url) ([string]$asset.digest).Substring(7)
$pin = Get-RuntimePin (Get-TypeSource (Join-Path $tree 'McpServer\OutlookAI.Core.AddIn\ServerDotnetRuntime.cs')) (Get-TypeSource (Join-Path $tree 'McpServer\OutlookAI.RuntimeSetup\PrivateRuntime.cs'))
$runtimePath = Get-Media $pin.File "https://builds.dotnet.microsoft.com$($pin.Path)" $pin.Sha512
if (-not $AiApps -and (Test-Path -LiteralPath (Join-Path $media 'ai-apps'))) { $AiApps = Join-Path $media 'ai-apps' }
$apps = @()
if ($AiApps) {
    $apps = @(@('claude.exe', 'codex.exe') | ForEach-Object { Join-Path $AiApps $_ })
    foreach ($a in $apps) { if (-not (Test-Path -LiteralPath $a -PathType Leaf)) { Stop-Refused "-AiApps has no $(Split-Path -Leaf $a): $AiApps" } }
}
$claudeCode = 'on'
if ($ClaudeCodeOff -or -not $AiApps) { $claudeCode = 'off' }
$older = $null
if (@($Cases | Where-Object { $AllCases[$_].Phases -contains 'NextReady' }).Count -gt 0) { $older = Get-Media "dotnet-runtime-$($OlderRuntime.Version)-win-x64.zip" "https://builds.dotnet.microsoft.com/dotnet/Runtime/$($OlderRuntime.Version)/dotnet-runtime-$($OlderRuntime.Version)-win-x64.zip" $OlderRuntime.Sha512 }

$runsRoot = Join-Path $repo '.work\release-rehearsals'
$runId = New-RunId (Get-Date) $sha "v$version"
if ($Execute) { $runId = (New-RunDirectory -Parent $runsRoot -RunId $runId).RunId }
$runDir = Join-Path $runsRoot $runId
Write-Host "== Invoke-ReleaseRehearsal: an installed $released updates itself to $version, on $($candidates -join ' or ')"
Write-Host "   candidate $($new.Path) ($($new.Length) bytes, sha256 $($new.Sha256))"
if ($later) { Write-Host "   next      $($later.Path) ($($later.Length) bytes, sha256 $($later.Sha256)), for $(@($Cases | Where-Object { $AllCases[$_].Later }) -join ', ')" }
Write-Host "   release   $releasedPath, as GitHub publishes it"
Write-Host "   AI apps   $(if ($AiApps) { "$AiApps; the released version registered in Claude Code: $claudeCode" } else { 'none on the guest: -AiApps' })"
Write-Host "   cases     $($Cases -join ', ')"
if ($leftOut) { Write-Host "   LEFT OUT  $missing" }
Write-Host "   results   $runDir"
if (-not $Execute) { Write-Host 'DRY RUN - no guest touched. Add -Execute to run it.'; exit 0 }

$script:LogPath = Join-Path $runDir 'run.log'
$stage = Join-Path $runDir 'stage'
New-Item -ItemType Directory -Force -Path $stage | Out-Null
$utf8 = New-Object System.Text.UTF8Encoding($false)
[System.IO.File]::WriteAllText((Join-Path $stage 'claude-stand-in.cs'), (Get-ClaudeStandInSource (Join-Path $tree 'McpServer\OutlookAI.McpServer.Tests')), $utf8)
# One update: the version that is installed, the one its updater finds, and what GitHub says of that one.
function New-Update([string] $OldVersion, [string] $OldPath, $To) {
    $dir = Join-Path $stage "to-v$($To.Version)"
    New-Item -ItemType Directory -Force -Path $dir | Out-Null
    $answer = Join-Path $dir 'latest.json'
    [System.IO.File]::WriteAllText($answer, (ConvertTo-CandidateRelease -Json $json -Version $To.Version -Notes $To.Notes -Length $To.Length -Sha256 $To.Sha256.ToLowerInvariant() -NowUtc ([DateTime]::UtcNow.ToString('yyyy-MM-ddTHH:mm:ssZ'))), $utf8)
    return @{
        Files    = @($To.Path, $OldPath, $answer)
        Settings = @{
            candidateFile = (Split-Path -Leaf $To.Path); candidateVersion = $To.Version; candidateTag = "v$($To.Version)"; candidateSha256 = $To.Sha256
            releasedFile = (Split-Path -Leaf $OldPath); releasedVersion = $OldVersion
            downloadPath = "/$Repository/releases/download/v$($To.Version)/OutlookAI-v$($To.Version).exe"
        }
    }
}
$update = New-Update $released $releasedPath $new
$nextUpdate = $null
if ($later) { $nextUpdate = New-Update $version $new.Path $later }
$settings = [ordered]@{
    latestPath = "/repos/$Repository/releases/latest"
    runtimeFile = $pin.File; runtimePath = $pin.Path; runtimeVersion = $pin.Version; runtimeLimitSeconds = $pin.LimitSeconds
    olderRuntimeVersion = $OlderRuntime.Version; olderRuntimeFile = $(if ($older) { Split-Path -Leaf $older })
    profile = 'OutlookAI-Tier'; withServer = (-not $NoAgent)
}
$files = @($runtimePath, (Join-Path $stage 'claude-stand-in.cs'), (Join-Path $tree 'Testbed\guest\McpStdioClient.ps1'))
# Copied now, so that every case of a run has the same files, whatever is edited meanwhile.
foreach ($f in @('Testbed\guest\Measure-ReleaseRehearsal.ps1', 'Testbed\guest\RehearsalPractice.ps1', 'Testbed\guest\OpenChat.cs', 'Testbed\guest\Set-OfficeFirstRunSuppressed.ps1', 'Testbed\guest\ScriptHelpers.ps1', 'Testbed\guest\OutlookDialogUia.ps1', 'Testbed\guest\Register-InteractiveTask.ps1', 'Testbed\guest\Set-GuestClockHold.ps1', 'McpServer\OutlookAI.Core.AddIn\NativeWindows.cs')) {
    Copy-Item -LiteralPath (Join-Path $repo $f) -Destination $stage
    $files += Join-Path $stage (Split-Path -Leaf $f)
}

# =================================================================================================
# 3. Wait, 4. run, 5. rest.
# =================================================================================================
$testbed = [System.IO.File]::ReadAllText((Join-Path $repo 'Testbed\testbed.json')) | ConvertFrom-Json
$verdict = 'INFRA'
$why = ''
$guest = ''
$touched = $false
$session = $null
$reason = "$LeaseReasonPrefix $runId"
$done = @()
try {
    $what = "Invoke-ReleaseRehearsal run $runId, v$version"
    $since = $null
    $said = [DateTime]::MinValue
    $deadline = (Get-Date).AddMinutes($QueueTimeoutMinutes)
    $ticket = Join-TestbedQueue -Run $runId -What $what -Candidates $candidates
    try {
        while (-not $guest) {
            $wait = @()
            $look = Test-TestbedGate
            if (-not $look.Go) { $wait += $look.Why }
            else {
                $ahead = Get-TestbedQueueTurn -Ticket $ticket -Run $runId -Candidates $candidates
                foreach ($name in $candidates) {
                    if ($ahead.ContainsKey($name)) { $wait += "$name is wanted first by run $($ahead[$name])"; continue }
                    if ((Get-LeaseDecision (Get-TestbedLease -VMName $name) $reason ([DateTimeOffset]::UtcNow.ToUnixTimeSeconds()) -IsAlive ${function:Test-TestbedTicketAlive}) -eq 'theirs') { $wait += "$name is leased by somebody else"; continue }
                    $start = Enter-TestbedStart -Look $look -Run $runId -VmName $name -Ticket $ticket
                    if (-not $start.Go) { $wait += $start.Why; break }
                    try {
                        try { & (Join-Path $PSScriptRoot 'Set-TestbedLease.ps1') -VMName $name -Minutes 60 -Reason $reason | Out-Null; $guest = $name } catch { $wait += $_.Exception.Message }
                        if ($guest) { Register-TestbedStart -Start $start -Run $runId -VmName $name -VmProcessors ([int](Get-VM -Name $name).ProcessorCount) }
                    }
                    finally { Exit-TestbedStart $start }
                    if ($guest) { break }
                }
            }
            if ($guest) { break }
            if ($null -eq $since) { $since = Get-Date }
            if ((Get-Date) -ge $deadline) { throw (Format-TestbedGaveUp $QueueTimeoutMinutes ($wait -join '; ')) }
            if (((Get-Date) - $said).TotalSeconds -ge 60) {
                Say (Format-TestbedWaitLine -Since $since -Why ($wait -join '; ') -First ($said -eq [DateTime]::MinValue))
                Set-TestbedWaiting -What $what -Why ($wait -join '; ') -Since $since
                $said = Get-Date
            }
            [void](Wait-TestbedChange)
        }
    }
    finally { Exit-TestbedQueue $ticket; if ($null -ne $since) { Remove-TestbedWaiting } }
    Say "leased $guest"

    $checkpoint = Get-RestingCheckpoint $guest $testbed
    if (-not $checkpoint -or @(Get-TestbedCheckpointNames (Get-TestbedVmId $guest)) -notcontains $checkpoint) { throw "$guest has no frozen checkpoint '$checkpoint'" }
    if (@(Get-VMNetworkAdapter -VMName $guest | Where-Object { $_.SwitchName }).Count -gt 0) { throw "$guest has a network - the released version must reach no real GitHub from there" }
    $credential = & (Join-Path $PSScriptRoot 'Get-GuestCredential.ps1') -RepoRoot $CredentialRepoRoot -VMName $guest
    $touched = $true
    $clock = [System.Diagnostics.Stopwatch]::StartNew()
    foreach ($case in $Cases) {
        $caseDir = Join-Path $runDir $case
        New-Item -ItemType Directory -Force -Path $caseDir | Out-Null
        $withApps = ($apps.Count -gt 0 -and $AllCases[$case].Apps)
        $pair = $update
        if ($AllCases[$case].Later) { $pair = $nextUpdate }
        foreach ($k in $pair.Settings.Keys) { $settings[$k] = $pair.Settings[$k] }
        $settings.runtime = $AllCases[$case].Runtime
        $settings.otherUser = ($AllCases[$case].Phases -contains 'OtherUser')
        $settings.aiApps = $withApps
        $settings.claudeCode = 'off'
        if ($withApps) { $settings.claudeCode = $claudeCode }
        $rehearsal = Join-Path $caseDir 'rehearsal.json'
        [System.IO.File]::WriteAllText($rehearsal, ($settings | ConvertTo-Json), $utf8)
        & (Join-Path $PSScriptRoot 'Set-TestbedLease.ps1') -VMName $guest -Minutes 60 -Reason $reason | Out-Null
        if ($null -ne $session) { Remove-PSSession $session -ErrorAction SilentlyContinue; $session = $null }
        [void](Restore-TestbedCheckpoint -Name $guest -Checkpoint $checkpoint -Start)
        Say "case ${case}: restored $checkpoint and running, v$($settings.releasedVersion) to v$($settings.candidateVersion)"
        $session = Open-TestbedSession -VMId (Get-TestbedVmId $guest) -Credential $credential -Say { param($line) Say $line }
        Invoke-Command -Session $session -ScriptBlock { param($d) New-Item -ItemType Directory -Force -Path (Join-Path $d 'results') | Out-Null } -ArgumentList $GuestDir
        $toStage = @($files) + $pair.Files + $rehearsal
        if ($AllCases[$case].Phases -contains 'NextReady') { $toStage += $older }
        if ($withApps) { $toStage += $apps }
        foreach ($f in $toStage) { Copy-Item -LiteralPath $f -Destination (Join-Path $GuestDir (Split-Path -Leaf $f)) -ToSession $session -Force }
        Say "staged $($toStage.Count) files"

        foreach ($phase in $AllCases[$case].Phases) {
            & (Join-Path $PSScriptRoot 'Set-TestbedLease.ps1') -VMName $guest -Minutes 60 -Reason $reason | Out-Null
            Say "phase $phase"
            $timeout = $PhaseTimeoutSeconds
            if ($phase -eq 'UpdateStalls') { $timeout += $pin.LimitSeconds }
            $left = [int]($LimitMinutes * 60 - $clock.Elapsed.TotalSeconds)
            if ($left -lt 60) { throw "the limit of $LimitMinutes minutes was reached before $case, $phase" }
            $timeout = [math]::Min($timeout, $left)
            $text = Invoke-Command -Session $session -ScriptBlock $PhaseCall -ArgumentList $GuestDir, (Get-PhaseCommand $phase), ($ElevatedPhases -contains $phase), $timeout, "$GuestDir\$phase" 2>&1 | Out-String -Width 400
            [System.IO.File]::WriteAllText((Join-Path $caseDir "$phase.out.txt"), $text)
            Copy-Item -Path "$GuestDir\results\*" -Destination $caseDir -FromSession $session -Recurse -Force -ErrorAction SilentlyContinue
            $record = Join-Path $caseDir "$phase.json"
            if (-not (Test-Path -LiteralPath $record)) { $done += [pscustomobject]@{ Phase = "$case, $phase"; Ok = $false; Checks = @([pscustomobject]@{ what = 'the phase wrote its record'; ok = $false; seen = "$phase.out.txt" }) } }
            else { $r = [System.IO.File]::ReadAllText($record) | ConvertFrom-Json; $done += [pscustomobject]@{ Phase = "$case, $phase"; Ok = [bool]$r.ok; Checks = @($r.checks) } }
            foreach ($c in @($done[-1].Checks | Where-Object { -not $_.ok })) { Say "  FAIL $($c.what) - $($c.seen)" }
            # Nothing means anything on a guest that was not prepared. After that, every phase says what it finds.
            if ($phase -eq 'Prepare' -and -not $done[-1].Ok) { throw 'the guest could not be prepared' }
            # A phase that hung leaves its windows and programs behind, and the next one would measure those.
            if ($AllCases[$case].Extra -and -not (Test-Path -LiteralPath $record)) { Say "the rest of case $case is left out"; break }
        }
        Say "case $case done"
    }
    $verdict = Get-RehearsalVerdict $done $true
    if ($verdict -eq 'FAIL') { $why = (@($done | Where-Object { -not $_.Ok } | ForEach-Object { $_.Phase }) -join '; ') + ' did not hold' }
}
catch { $verdict = Get-RehearsalVerdict $done $false; $why = $_.Exception.Message; Say "STOPPED: $why" }
finally {
    if ($null -ne $session) { Remove-PSSession $session -ErrorAction SilentlyContinue }
    # A run that stood still for longer than its lease no longer has the guest, and leaves it to whoever has.
    $mine = $false
    if ($guest) {
        try { & (Join-Path $PSScriptRoot 'Set-TestbedLease.ps1') -VMName $guest -Minutes 30 -Reason $reason | Out-Null; $mine = $true }
        catch { Say "NOT RESTING $guest, which this run no longer has: $($_.Exception.Message)"; if ($verdict -eq 'PASS') { $verdict = 'INFRA'; $why = "$guest was taken over before it was at rest" } }
    }
    if ($mine -and $touched) {
        try {
            $after = Restore-TestbedCheckpoint -Name $guest -Checkpoint $checkpoint
            if ($after -eq 'Running') { Save-VM -Name $guest }
            $after = Get-TestbedVmState $guest
            if (@('Saved', 'Off') -notcontains $after) { throw "$guest is $after" }
            Say "rested: $checkpoint restored, $guest $after"
        }
        catch { Say "REST FAILED - restore $checkpoint on $guest and save it by hand: $($_.Exception.Message)"; if ($verdict -eq 'PASS') { $verdict = 'INFRA'; $why = "$guest is not at rest" } }
    }
    if ($mine) { & (Join-Path $PSScriptRoot 'Set-TestbedLease.ps1') -VMName $guest -Release -Reason $reason | Out-Null; Say "released the lease on $guest" }
}
$summary = @("$verdict - an installed $released updating itself to $version on ${guest}, $(if ($apps.Count) { "Claude Code and Codex there, the released version registered in Claude Code: $claudeCode" } else { 'no AI app there' }), $(Get-Date -Format 'yyyy-MM-dd HH:mm')$(if ($why) { " - $why" })", "candidate sha256 $($new.Sha256)$(if ($later) { "; next v$($later.Version) sha256 $($later.Sha256)" })")
if ($leftOut) { $summary += "LEFT OUT - $missing" }
foreach ($d in $done) { $summary += "$($d.Phase)"; foreach ($c in $d.Checks) { $summary += "  $(if ($c.ok) { 'ok  ' } else { 'FAIL' }) $($c.what) - $($c.seen)" } }
[System.IO.File]::WriteAllLines((Join-Path $runDir 'summary.txt'), $summary)
[System.IO.File]::WriteAllText((Join-Path $runDir 'summary.json'), (New-RehearsalRecord -RunId $runId -Verdict $verdict -Why $why -Guest $guest -Installer $new -Cases $Cases -Results $runDir | ConvertTo-Json -Depth 5), $utf8)
Say "VERDICT: $verdict$(if ($why) { " - $why" }) - $(Join-Path $runDir 'summary.txt')"
exit $ExitCodes[$verdict]
