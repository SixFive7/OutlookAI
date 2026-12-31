# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1
<#
    ============================================================================================
    2026-11-18: THE DEFAULT IS THE .NET 11 SDK (Q172), AND A GUEST MAY HOLD SEVERAL SDKs.
    ============================================================================================

    The maintainer moved OutlookAI to .NET 11 on 2026-11-18 (Q172), so the default installer is
    dotnet-sdk-11.0.100-win-x64.exe and the default prefix '11.'. That is the only SDK a machine
    needs. The base checkpoints of today hold SDK 11.0.100 BESIDE a .NET 10 SDK, from the weeks in
    which branches still on .NET 10 had to build on them as well (Testbed/MEDIA.md, "The .NET
    SDK"); a machine built again leaves the .NET 10 SDK out. For a second SDK beside the first, run
    this once per SDK, with that SDK's installer, hash and an exact prefix:
    -ExpectedSdkVersionPrefix '10.0.404' installed 10.0.404 on a guest whose 10.0.401 would have
    satisfied '10.'.

    Rung 2 now builds its probe for the major the prefix names - net11.0-windows for '11.',
    net10.0-windows for '10.0.404' - and pins that SDK with a global.json in the probe folder,
    so on a guest with several SDKs it proves the one asked for, not merely the newest. Rungs 3
    and 4 build the suite with whatever SDK the guest picks for it, as a run does.

    ============================================================================================
    RUN 2026-09-17 ON `OutlookAI-Indexed`. VERDICT: TEST-READY. AND IT FAILED THE FIRST TIME.
    ============================================================================================

    This banner replaces the "never been executed" one. What it did, on OAI-INDEXED over
    PowerShell Direct, elevated, 64-bit:

      * hashed the staged installer and matched it;
      * installed .NET SDK 10.0.401 with /install /quiet /norestart /log - and `/log` IS accepted
        by the bundle, which had been flagged as the likeliest thing to be wrong and was not;
      * rung 1: `10.0.401`, x64 RID;
      * rung 2: a throwaway net10.0-windows project restored, built and RAN offline against the
        staged folder feed - `OUTLOOKAI-SDK-PROBE-OK 10.0.12 x64`;
      * rung 3: the real suite enumerated, **2,698 tests discovered**;
      * rung 4: 17 tests executed, 0 failed.

    THE FIRST RUN REPORTED `BROKEN` ON A MACHINE WHERE EVERYTHING HAD WORKED, and the bug is
    worth reading before touching this file. `Start-Process -PassThru` returns a Process object
    whose native handle is NOT retained, so once the process exits `.ExitCode` reads `$null`.
    Every rung compared that `$null` against 0, failed, and printed its own tell: "the installer
    exited ." and "dotnet --list-sdks exited " - an EMPTY code, not a bad one. The SDK was
    installed correctly the whole time and `dotnet --list-sdks` was printing `10.0.401` two lines
    below the failure it caused.

    The fix is to read `.Handle` before waiting, which forces the handle to be cached; there is
    now also an explicit `$null` branch, because an empty exit code and a failing command must
    never again be reported as the same thing. A second PowerShell trap was hit while fixing it
    and is recorded where it happened: `throw ("a" + <newline> + "b")` does not parse.

    WHAT IS STILL NOT PROVEN BY THIS SCRIPT, and it is deliberate: that the LIVE TIER passes.
    TEST-READY means `dotnet test` builds, discovers and executes here. The tier needs the
    per-guest `live-test-settings.json` - which names the guest's stores, and which
    host/New-LiveTestSettings.ps1 renders only once those names have been read off the guest -
    and it must run through guest/Register-InteractiveTask.ps1, because Outlook cannot finish
    starting in session 0 and a tier run over PowerShell Direct hangs rather than failing.

    That class of script has just cost this project five failed builds, so the logic below is
    deliberately dull. Every mechanism it uses is one this testbed has already proved somewhere
    else - staged, hash-pinned media (guest/Install-MailSink.ps1), a quiet installer with no UI
    (the Office Deployment Tool, Testbed/MEDIA.md), the two-axis guest guard
    (guest/Set-OutlookIndexingDisabled.ps1), and a -Verify that asks the real thing rather than
    reading back what it wrote. Nothing here is clever, and that is the point.

    Replace this banner with what it actually did once it has run on a guest, and say which of
    the four verdicts it printed.

.SYNOPSIS
    Installs the .NET SDK on a testbed guest from staged media, and then PROVES `dotnet test`
    can run the suite rather than reporting that an installer exited zero.

.DESCRIPTION
    RUN ON THE GUEST. Windows PowerShell 5.1 - no ternary, no `??`, no `-p` on mkdir.
    NEVER run this on the maintainer's workstation. It refuses there; see THE GUARD below.

    WHY THIS EXISTS. The live tier is an xUnit suite invoked by `dotnet test`, and
    Testbed/README.md question 13 records that nothing has ever run it on a guest, "which the
    guest cannot run, having no SDK". That single missing precondition is the blocker under
    roughly twenty TODO items that need a live Outlook profile. The guests are built from the
    answer file and get Windows and Office and nothing else -
    Testbed/host/Publish-GuestPayload.ps1 publishes `--self-contained` precisely because the
    first corpus build on a fresh guest died with "You must install .NET to run this
    application".

    WHY AN SDK ON THE GUEST, AND NOT A RUNNER BUILT ON THE HOST. The live tier's safety
    machinery - the per-store count tripwire, the StoreWriteAllowlist, the signature-directory
    snapshot, the zero-artifact sweep - lives in xUnit FIXTURES, not in the tools. Running the
    tier by any route that is not `dotnet test` would run it with its guards absent, on a real
    mailbox. That is worse than not running it at all, and it is why the answer is an SDK rather
    than a cleverer launcher.

    WHAT AN SDK ALONE DOES NOT BUY, WHICH IS THE PART THAT WILL BITE FIRST. `dotnet test` needs
    three things on the guest and the SDK is only one of them:

      1. THE SDK.               This script, from staged media.
      2. THE SOURCE.            The suite is built from source; there is no prebuilt test
                                assembly. Testbed/host/Publish-LiveTierPayload.ps1 stages it.
      3. THE NuGet PACKAGES.    54 packages, ~76 MB, and THE GUEST HAS NO NETWORK. A restore
                                that reaches nuget.org is a restore that fails. The same host
                                script stages them as a folder feed, and -Execute writes the
                                NuGet.config that makes it the ONLY source.

    A machine with 1 but not 2 and 3 gets the SDK-ONLY verdict below, which is a real state and
    is reported as one rather than as a success.

    WHY THE INSTALLER AND NOT THE ZIP. Because it is the mechanism this machine already uses:
    staged media plus a quiet, UI-less installer is exactly how Office gets onto a guest
    (`setup.exe /configure Testbed.xml`, with `Display Level="None"`). The .exe also puts dotnet
    on the MACHINE PATH, which matters more here than it looks - the live tier runs through
    guest/Register-InteractiveTask.ps1, and a scheduled task gets a fresh environment block
    built from the registry, so a machine-wide PATH is what makes `dotnet` resolvable in session
    1 without a logon. An extracted zip would need DOTNET_ROOT and a PATH edit of our own, which
    is more moving parts for no gain.

    WHICH VERSION, AND WHY IT IS PINNED. .NET 11, x64, since 2026-11-18 (Q172; .NET 10 before
    it), when OutlookAI moved to .NET 11. The projects in McpServer/ target `net11.0-windows` from
    the commit that moved the code, and `net10.0-windows` before it, which SDK 11 builds with a
    .NET 10 SDK's packs beside it (Testbed/MEDIA.md); OutlookAI.Core additionally
    targets `net48`, which needs no separate install because it builds against the
    `Microsoft.NETFramework.ReferenceAssemblies` package (in the staged feed). There is NO
    global.json anywhere in the repository, so nothing pins a feature band, and a guest builds
    with the newest SDK it has. The default below pins the version the HOST runs anyway, because
    the host is what publishes the payload the guest measures with, and one toolchain across
    both machines is one fewer difference to suspect when a guest behaves unlike the host - the
    same reasoning Testbed/MEDIA.md applies to locale and to the Office build gap.

    x64 IS NOT OPTIONAL. Both the server and the test project set PlatformTarget x64, and the
    index tier reads the Search.CollatorDSO OLE DB provider, which has no 32-bit story in this
    arrangement.

    WHAT -Verify ACTUALLY PROVES, AND WHY IT IS NOT `dotnet --info`. `dotnet --info` proves an
    installer exited zero. The thing being enabled is `dotnet test`, so -Verify drives it, in
    four rungs that get progressively closer to the real question. Where the suite is staged and
    the SDK that builds it is the one asked for, rungs 3 and 4 run first and rung 2 only when one of
    them fails, since they show all it does (2026-12-28):

      1. THE SDK ANSWERS.      `--list-sdks` reports an SDK matching -ExpectedSdkVersionPrefix,
                               and `--info` reports a win-x64 RID. Anything else is the wrong
                               installer.
      2. IT BUILDS OFFLINE.    A throwaway console project for the prefix's major -
                               `net11.0-windows` for '11.' - is created, restored, built and
                               RUN, by that SDK: a global.json in the probe folder pins it, so a
                               guest holding several SDKs proves the one asked for. It has no
                               PackageReference, so it needs no feed at all - which separates
                               "the SDK is broken" from "the offline feed is missing", two
                               failures that otherwise look identical on a machine with no
                               network.
      3. THE SUITE ENUMERATES. `dotnet test --list-tests` against the real test project. This
                               restores from the staged feed, builds every referenced project,
                               launches the test host and asks xUnit what it has. If that
                               prints tests, the whole chain works.
      4. A TEST ACTUALLY RUNS. One named T1 class is executed. Rung 3 proves discovery; only
                               execution proves the test host can load and run the assembly.

    MAILBOX SAFETY - READ THIS BEFORE CHANGING THE FILTER. Rung 4 runs tests on a machine that
    may have a real Outlook profile on it, so the selection is guarded twice. The filter is
    ALWAYS `Category!=Live` ANDed with a named class, the script REFUSES if -SmokeTestFilter is
    empty or itself mentions Live, and the default class - T1/CorpusTagSeparationTests - is pure
    in-memory string work with no COM, no store and no filesystem. Rung 3 is discovery only and
    executes nothing; checked on 2026-09-17, the suite contains NO MemberData and NO ClassData
    anywhere, only compile-time InlineData, so xUnit's discovery-time pre-enumeration of theory
    data cannot reach a data provider that touches Outlook. Nothing in this script starts
    Outlook, creates a COM object, touches MAPI, reads or writes a profile, or goes near a mail
    item.

    AND IT ANSWERS README QUESTION 12 BY CONSTRUCTION, which is worth knowing before anyone
    tries to solve that separately. The T3 harness finds the server through
    `AssemblyMetadata("McpServerExePath")`, an absolute path baked in AT BUILD TIME pointing
    into the repository's own bin tree; question 12 is open only because the guest could not
    build, so nothing ever put a binary there. A guest that builds the suite bakes a path into
    ITS OWN tree, where its own build has just put the exe. The staged
    `C:\OutlookAI-Q5\server\` payload stays what it is - the measurement driver's server - and
    the two stop needing to be the same path.

    IDEMPOTENT. Run it twice and the second run reports the SDK as already present, skips the
    installer and still runs the whole verification. There is no -Uninstall: removing an SDK is
    a Windows uninstall, the guest is disposable, and a checkpoint is the supported way back.

    STARTING STATE IT EXPECTS.
      * A guest checkpoint where Windows and Office are installed and you are logged on as
        -ExpectedUser.
      * An ELEVATED session. A machine-wide install and a machine-wide environment variable are
        both HKLM; the script asserts elevation rather than failing halfway with an
        access-denied nobody can interpret.
      * The SDK installer STAGED at -InstallerPath. It is not downloaded here, it is not in this
        repository, and the guest has no network. See Testbed/MEDIA.md.
      * Its published SHA-512 in -ExpectedSha512. There is no default and there must not be one
        - see THE HASH IS MANDATORY below.
      * For rungs 3 and 4: the source at -SourceRoot and the package feed at -OfflineFeed, both
        from Testbed/host/Publish-LiveTierPayload.ps1. Without them the run stops at SDK-ONLY
        and says so.
      * ~2.5 GB free on C:. The SDK is ~900 MB installed, the extracted package cache ~300 MB,
        and a Release build of the suite several hundred more.

    THE HASH IS MANDATORY, AND THAT IS DELIBERATE. -Execute refuses without -ExpectedSha512.
    guest/Install-MailSink.ps1 carries a default hash taken from a published manifest; this
    script carries none, because the agent that wrote it could not stage or download the file
    and a hash nobody has compared against anything is worse than an empty field - it reads as
    verified. Microsoft publishes the SHA-512 for every installer on the .NET download page and
    in its release metadata; Testbed/host/Publish-LiveTierPayload.ps1 prints the hash of the
    file you staged so the two can be compared in one line. Record it in Testbed/MEDIA.md once,
    and this parameter stops being work.

    THE GUARD, AND IT HAS TWO AXES ON PURPOSE. Same rule and same fail-closed shape as
    Assert-TestbedGuest in Testbed/guest/OutlookMapiInterop.ps1 - restated here rather than
    dot-sourced, for the reason Install-MailSink.ps1 gives: that file compiles Extended MAPI
    interop with Add-Type at dot-source time, and a script that has nothing to do with MAPI must
    not be able to die with a MAPI compile error. The second axis is the computer name, because
    what this script does to a machine is install software system-wide and edit a machine
    environment variable, and a workstation is exactly where that must never happen by accident.
    Both axes must pass, and the only way past either is to name the value you mean.

.PARAMETER InstallerPath
    The staged SDK installer on the guest. Never downloaded here.

.PARAMETER ExpectedSha512
    Microsoft's published SHA-512 for that file. REQUIRED for -Execute; there is no default and
    there must not be one. See THE HASH IS MANDATORY above.

.PARAMETER ExpectedSdkVersionPrefix
    What `dotnet --list-sdks` must report for the verification to accept the install. A prefix,
    so '11.' accepts any .NET 11 SDK and '10.0.404' pins one exactly. -Execute skips the
    installer when an SDK already matches it, so installing a second SDK of a major the guest
    already has takes the exact version. Its first number is also the major rung 2 builds for.

.PARAMETER DotnetRoot
    Where the installer puts dotnet. Only used as the fallback when `dotnet` is not yet on this
    session's PATH - a machine PATH edit is not visible to a shell that was already running.

.PARAMETER SourceRoot
    The staged repository source on the guest. Rungs 3 and 4 need it.

.PARAMETER OfflineFeed
    The staged folder feed of .nupkg files. Rungs 3 and 4 need it, because the guest has no
    network and every package the suite uses has to come from somewhere.

.PARAMETER TestProject
    The test project, relative to -SourceRoot.

.PARAMETER SmokeTestFilter
    The class rung 4 executes. ALWAYS ANDed with Category!=Live; see MAILBOX SAFETY above.

.PARAMETER Configuration
    Release by default, matching the release build and what a measurement run should use.

.PARAMETER ProbeDir
    Where rung 2's throwaway console project is written. Removed afterwards unless -KeepProbe.

.PARAMETER ExpectedUser
    Accounts this script is allowed to run as. The guests autologon as vmadmin. The default IS
    the guard; do not widen it.

.PARAMETER ExpectedComputerNamePrefix
    Computer-name prefix this script is allowed to run on. Testbed/host/New-AnswerFile.ps1
    derives a guest's name by replacing 'OutlookAI-' with 'OAI-'.

.PARAMETER Execute
    Install. Without it, prints what it would do and changes nothing.

.PARAMETER Verify
    Run the four rungs and report a verdict. Writes nothing but its own log, the throwaway probe
    project (which it removes) and the test project's own build output - a build is not
    optional, since a build happening at all is part of what is being proven.

.PARAMETER SkipVerify
    With -Execute only: install, write the machine environment and the NuGet.config, and stop -
    VERDICT: INSTALLED, exit 0 - without the four rungs. For a FROZEN guest (Q130 (a)), where
    every second between the restore and the next checkpoint moves the frozen instant: verify
    with -Verify after that checkpoint is taken, as Docs/live-tier-on-the-vm.md section 4.12 does.
    Nothing else should pass it; a run never does.

.PARAMETER KeepProbe
    Leave rung 2's throwaway project behind for inspection.

.PARAMETER LogPath
    Transcript file. Everything printed also lands here.

.EXAMPLE
    .\Install-DotnetSdk.ps1
    .\Install-DotnetSdk.ps1 -ExpectedSha512 <hash> -Execute
    .\Install-DotnetSdk.ps1 -Verify
#>
[CmdletBinding()]
param(
    [string]   $InstallerPath             = 'C:\OutlookAI-Q5\media\dotnet-sdk-11.0.100-win-x64.exe',
    [string]   $ExpectedSha512,
    [string]   $ExpectedSdkVersionPrefix  = '11.',
    [string]   $DotnetRoot                = 'C:\Program Files\dotnet',
    [string]   $SourceRoot                = 'C:\OutlookAI-Q5\src',
    [string]   $OfflineFeed               = 'C:\OutlookAI-Q5\nuget-offline',
    [string]   $TestProject               = 'McpServer\OutlookAI.McpServer.Tests\OutlookAI.McpServer.Tests.csproj',
    [string]   $SmokeTestFilter           = 'CorpusTagSeparationTests',
    [ValidateSet('Release', 'Debug')] [string] $Configuration = 'Release',
    [string]   $ProbeDir                  = 'C:\OutlookAI-Q5\sdk-probe',
    [string[]] $ExpectedUser              = @('vmadmin'),
    [string]   $ExpectedComputerNamePrefix = 'OAI-',
    [int]      $InstallTimeoutMinutes     = 30,
    [int]      $BuildTimeoutMinutes       = 30,
    [switch]   $Execute,
    [switch]   $Verify,
    [switch]   $SkipVerify,
    [switch]   $KeepProbe,
    [string]   $LogPath                   = 'C:\OutlookAI-Q5\install-dotnet-sdk.log'
)

$ErrorActionPreference = 'Stop'

# The major the prefix names: what rung 2 builds its probe for (net<major>.0-windows) and pins.
$probeMajor = ''
if ($ExpectedSdkVersionPrefix -match '^(\d+)\.') { $probeMajor = $Matches[1] }
if (-not $probeMajor) {
    throw "REFUSING TO RUN: -ExpectedSdkVersionPrefix is '$ExpectedSdkVersionPrefix'. It must begin with a major version and a dot - '11.' for any .NET 11 SDK, '10.0.404' for that one."
}

# ---------------------------------------------------------------------------------------------
# Everything this script writes or runs, named in one place, so the blast radius is readable
# without reading the code.
# ---------------------------------------------------------------------------------------------

# The installer's own switches. /quiet is the Office-install equivalent of Display Level="None":
# an installer UI on an unattended guest is a hang, not a prompt. /norestart because a reboot
# mid-build is decided by a human, not by a bundle.
$InstallerArguments = @('/install', '/quiet', '/norestart')

# WiX bundle exit codes. 3010 is a SUCCESS that wants a reboot; treating it as a failure would
# fail a perfectly good install, and treating it as an ordinary success would hide the reboot.
$ExitOk = 0
$ExitRebootRequired = 3010

# Machine-wide environment. Both are documented .NET CLI variables and both matter on a machine
# with no route to the outside: the first stops the CLI trying to post telemetry it can never
# deliver, the second keeps the first-run banner out of captured output that gets parsed.
$MachineEnvironment = @(
    @{ Name = 'DOTNET_CLI_TELEMETRY_OPTOUT'; Value = '1'; Why = 'No telemetry. The guest has no network; an attempt is a delay, not a send.' }
    @{ Name = 'DOTNET_NOLOGO';               Value = '1'; Why = 'No first-run banner in output this script parses.' }
)

# The NuGet configuration -Execute writes at the source root. <clear/> is the load-bearing line:
# without it, an inherited nuget.org source turns every restore on an offline machine into a
# timeout, and the error names a network fault rather than a missing package.
$NuGetConfigName = 'NuGet.config'

# The verdicts. Four, because "installed" and "the tier can run" are different states and so are
# the two ways of not getting there.
$VerdictSdkAbsent = 'SDK-ABSENT'
$VerdictSdkOnly   = 'SDK-ONLY'
$VerdictTestReady = 'TEST-READY'
$VerdictBroken    = 'BROKEN'

# travels-alone: Testbed/README.md sections 1 and 1c copy this script to a fresh machine on its own.
# It puts the SDK there before anything else is staged, so it keeps its own copy of Say, one of the
# helpers the scripts share, which Tools/Checks/check-powershell-51.ps1 check 4 holds identical to
# the one in ScriptHelpers.ps1 (Q154, Q166 (b), decision 215 (a)).
function Say([string] $m) {
    $line = "[{0:HH:mm:ss}] {1}" -f (Get-Date), $m
    Write-Host $line
    $log = $script:LogPath
    if ($log) {
        try {
            $dir = Split-Path -Parent $log
            if ($dir -and -not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
            Add-Content -LiteralPath $log -Value $line -Encoding UTF8
        }
        catch {
            # A log that cannot be written must not stop the work it was recording.
        }
    }
}

# ---------------------------------------------------------------------------------------------
# THE GUARD. FIRST CALL IN EVERY PATH, -Verify included - a verification builds a Release tree
# inside the source root and executes test code, and neither belongs on a workstation either.
# ---------------------------------------------------------------------------------------------
# The guest guard: Test-GuestIdentity and Assert-TestbedGuestIdentity, copies of ScriptHelpers.ps1's that
# Tools/Checks/check-powershell-51.ps1 check 4 holds identical, then what this script would have done elsewhere.
function Test-GuestIdentity {
    param([string] $UserName, [string] $ComputerName, [string[]] $Users, [string] $Prefix)
    $userOk = $false
    foreach ($u in $Users) { if ($UserName -eq $u) { $userOk = $true } }
    $machineOk = [bool]($Prefix -and $ComputerName -and $ComputerName.StartsWith($Prefix, [System.StringComparison]::OrdinalIgnoreCase))
    return ($userOk -and $machineOk)
}

function Assert-TestbedGuestIdentity {
    param([string] $Why)
    $users = @($script:ExpectedUser)
    $prefix = [string]$script:ExpectedComputerNamePrefix
    if (Test-GuestIdentity -UserName $env:USERNAME -ComputerName $env:COMPUTERNAME -Users $users -Prefix $prefix) { return }
    throw ("REFUSING TO RUN.`n`n  logged on as : '{0}'          (allowed: {1})`n  computer name: '{2}'      (must start with: '{3}')`n`n{4}" -f $env:USERNAME, ($users -join ', '), $env:COMPUTERNAME, $prefix, $Why)
}

$GuestGuardWhy = @"
This script installs a .NET SDK system-wide, edits machine environment variables, and then
builds and executes test code out of a staged source tree. None of that belongs on a machine
with real mail on it, and an SDK arriving on a workstation by accident is the kind of change
nobody attributes correctly weeks later.

The testbed guests autologon as 'vmadmin' (Testbed/README.md section 2), and
Testbed/host/New-AnswerFile.ps1 derives their computer name by replacing 'OutlookAI-' with
'OAI-', so a guest built from the answer file matches both axes. If you named a guest something
else, say so:

    -ExpectedUser <username> -ExpectedComputerNamePrefix <prefix>

Do not 'fix' this by widening either default. The defaults are the guard.
"@

# The elevation guard: Test-IsElevated and Assert-Elevated, copies of ScriptHelpers.ps1's that
# Tools/Checks/check-powershell-51.ps1 check 4 holds identical, then what this script would have done.
function Test-IsElevated {
    $id = [System.Security.Principal.WindowsIdentity]::GetCurrent()
    $p = New-Object System.Security.Principal.WindowsPrincipal($id)
    return $p.IsInRole([System.Security.Principal.WindowsBuiltInRole]::Administrator)
}

function Assert-Elevated([string] $Why) {
    if (Test-IsElevated) { return }
    throw "REFUSING TO RUN: this session is not elevated.`n`n$Why"
}

$ElevatedWhy = @"
A machine-wide SDK install writes under Program Files and the machine environment block. An
unelevated run would fail somewhere in the middle, having installed some of it, which is the one
outcome worse than not running at all.
"@

# The filter guard. Rung 4 executes tests on a machine that may carry a real Outlook profile,
# so the Category!=Live half is added HERE and cannot be removed by a parameter.
function Get-SmokeFilter {
    if ([string]::IsNullOrWhiteSpace($SmokeTestFilter)) {
        throw 'REFUSING TO RUN: -SmokeTestFilter is empty. An empty filter would run the whole suite, live tier included, against whatever mailbox this guest is pointed at.'
    }
    if ($SmokeTestFilter -match '(?i)live') {
        throw "REFUSING TO RUN: -SmokeTestFilter is '$SmokeTestFilter', which names Live. Rung 4 is a smoke test, not a tier run; the live tier runs through the runbook, with its fixtures, never from here."
    }
    return "Category!=Live&FullyQualifiedName~$SmokeTestFilter"
}

# ---------------------------------------------------------------------------------------------
# Running dotnet. Output goes to a FILE and is read back, never streamed through the call: a
# build that spawns its own children can hold the pipe open long after it has finished, and the
# declared timeout then never fires. MSBuild node reuse is off for the same family of reason -
# a guest that gets checkpointed should not carry idle MSBuild workers into the checkpoint.
# ---------------------------------------------------------------------------------------------
function Invoke-Dotnet {
    param(
        [Parameter(Mandatory = $true)] [string]   $DotnetPath,
        [Parameter(Mandatory = $true)] [string[]] $Arguments,
        [Parameter(Mandatory = $true)] [string]   $LogName,
        [int] $TimeoutMinutes = 30,
        [string] $WorkingDirectory
    )

    $logDir = Split-Path -Parent $LogPath
    if (-not $logDir) { $logDir = '.' }
    if (-not (Test-Path -LiteralPath $logDir)) { New-Item -ItemType Directory -Path $logDir -Force | Out-Null }

    $outFile = Join-Path $logDir ("dotnet-$LogName.out.txt")
    $errFile = Join-Path $logDir ("dotnet-$LogName.err.txt")
    foreach ($f in @($outFile, $errFile)) {
        if (Test-Path -LiteralPath $f) { Remove-Item -LiteralPath $f -Force }
    }

    $env:MSBUILDDISABLENODEREUSE = '1'
    # Nor the compiler server (VBCSCompiler), which outlived the build by ten idle minutes: on the Exchange VM a run
    # carried forward meets what the last one left, and its swap renames this tree.
    $env:UseSharedCompilation = 'false'
    $env:DOTNET_CLI_TELEMETRY_OPTOUT = '1'
    $env:DOTNET_NOLOGO = '1'

    # Start-Process joins -ArgumentList with spaces and quotes NOTHING, so an argument that
    # contains a space silently becomes two arguments. Every path here is space-free by default,
    # but -SourceRoot and -InstallerPath are parameters and 'C:\Program Files\...' is exactly the
    # value somebody would pass.
    $quoted = @()
    foreach ($a in $Arguments) {
        if ($a -match '\s') { $quoted += ('"' + $a + '"') } else { $quoted += $a }
    }

    $startArgs = @{
        FilePath               = $DotnetPath
        ArgumentList           = $quoted
        RedirectStandardOutput = $outFile
        RedirectStandardError  = $errFile
        NoNewWindow            = $true
        PassThru               = $true
    }
    if ($WorkingDirectory) { $startArgs['WorkingDirectory'] = $WorkingDirectory }

    Say ("    dotnet " + ($Arguments -join ' '))
    $process = Start-Process @startArgs
    # TOUCH .Handle BEFORE WAITING. Start-Process -PassThru hands back a Process object whose
    # native handle is not retained, and once the process exits .NET has nothing left to read the
    # code from: ExitCode comes back $null. Reading .Handle forces the handle to be cached, which
    # is what keeps ExitCode readable afterwards.
    # MEASURED 2026-09-17 on OAI-INDEXED, first run of this script: the SDK installed correctly and
    # every rung was then reported as a failure, because $null is not 0. The messages read
    # "the installer exited ." and "dotnet --list-sdks exited " - an EMPTY code, not a bad one,
    # which is the signature of this bug rather than of a failing command.
    $null = $process.Handle
    $exited = $process.WaitForExit($TimeoutMinutes * 60 * 1000)
    # The timeout overload returns as soon as the process object signals. Call the parameterless
    # overload afterwards so redirected output is flushed and the exit state has settled.
    if ($exited) { $process.WaitForExit() }

    if (-not $exited) {
        try { $process.Kill() } catch { }
        return [pscustomobject]@{
            ExitCode = -1
            TimedOut = $true
            Output   = (Get-DotnetLogText $outFile $errFile)
            OutFile  = $outFile
        }
    }

    return [pscustomobject]@{
        ExitCode = $process.ExitCode
        TimedOut = $false
        Output   = (Get-DotnetLogText $outFile $errFile)
        OutFile  = $outFile
    }
}

# Whether a dotnet call did what a rung asks: exit 0 - or an exit code that came back EMPTY while the
# output itself shows the work was done ($OutputProves). Reading .Handle (Invoke-Dotnet) narrows the
# Start-Process race without closing it: a process that is gone before .Handle is read leaves no code to
# read. Measured 2026-11-18 on both indexed guests while the host's processors were saturated: twice
# "FAIL rung 1: dotnet --list-sdks exited " with 10.0.401 listed on the next line. Every rung's output
# already holds its own proof - the SDK listed, the probe's sentinel, the tests counted - so that proof
# decides, and an empty code without it is still a failure; a call that timed out is always one. The
# process handle is not kept instead: that needs Process.Start with pipes, and a build server that
# inherits a pipe holds it open after dotnet exits (the stdout files Start-Process writes have no such
# trap). Pure.
function Test-DotnetSucceeded {
    param($Result, [bool] $OutputProves)
    if ($null -eq $Result -or $Result.TimedOut) { return $false }
    if ('' -eq [string]$Result.ExitCode) { return $OutputProves }
    return ($Result.ExitCode -eq 0)
}

# A dotnet call's exit code for a message: the code, or "(unread)" - never the empty string that once
# made an unread code look like a failing command. Pure.
function Format-DotnetExit($Result) {
    if ($null -eq $Result -or '' -eq [string]$Result.ExitCode) { return '(unread)' }
    return ('{0}' -f $Result.ExitCode)
}

# Says so when a rung passes on its output alone, so a log never hides that the code was not read.
function Confirm-DotnetSucceeded {
    param($Result, [bool] $OutputProves, [string] $What)
    $ok = Test-DotnetSucceeded $Result $OutputProves
    if ($ok -and '' -eq [string]$Result.ExitCode) { Say "    ($($What): its exit code could not be read; its output shows it worked)" }
    return $ok
}

function Get-DotnetLogText([string] $outFile, [string] $errFile) {
    $text = ''
    foreach ($f in @($outFile, $errFile)) {
        if (Test-Path -LiteralPath $f) {
            $chunk = Get-Content -LiteralPath $f -Raw -ErrorAction SilentlyContinue
            if ($chunk) { $text = $text + $chunk + "`n" }
        }
    }
    return $text
}

function Show-Tail([string] $text, [int] $lines = 25) {
    if (-not $text) { return }
    $all = $text -split "`r?`n"
    $start = [Math]::Max(0, $all.Count - $lines)
    for ($i = $start; $i -lt $all.Count; $i++) {
        if ($all[$i]) { Say ("      | " + $all[$i]) }
    }
}

# Resolve dotnet HONESTLY: PATH first, because that is what every other caller on this guest
# will get, and only then the install directory. Which one answered is reported, because "only
# the absolute path works" is a real and recoverable state - a machine PATH edit is invisible to
# a shell that was already running - and it is not the same as a healthy machine.
function Resolve-Dotnet {
    $onPath = Get-Command dotnet -CommandType Application -ErrorAction SilentlyContinue
    if ($onPath) {
        return [pscustomobject]@{ Path = $onPath.Source; From = 'PATH' }
    }
    $absolute = Join-Path $DotnetRoot 'dotnet.exe'
    if (Test-Path -LiteralPath $absolute) {
        return [pscustomobject]@{ Path = $absolute; From = 'DotnetRoot' }
    }
    return $null
}

function Update-SessionPath {
    $machine = [Environment]::GetEnvironmentVariable('Path', 'Machine')
    $user = [Environment]::GetEnvironmentVariable('Path', 'User')
    $parts = @()
    foreach ($p in @($machine, $user)) {
        if ($p) { $parts += ($p -split ';' | Where-Object { $_ }) }
    }
    $env:Path = ($parts -join ';')
}

# Rung 2: the SDK the prefix names restores, builds and runs a throwaway project offline, with no feed at all.
# $true when it does; what it says goes to the log, and why it did not into the notes.
function Test-SdkProbe([string] $DotnetPath) {
    $ok = $false
    if (Test-Path -LiteralPath $ProbeDir) { Remove-Item -LiteralPath $ProbeDir -Recurse -Force }
    New-Item -ItemType Directory -Path $ProbeDir -Force | Out-Null

    $sentinel = 'OUTLOOKAI-SDK-PROBE-OK'
    $probeProj = Join-Path $ProbeDir 'SdkProbe.csproj'
    $probeMain = Join-Path $ProbeDir 'Program.cs'
    $probeTfm = 'net' + $probeMajor + '.0-windows'

    # The SDK the prefix names builds the probe, not merely the newest the guest has: a guest
    # may hold several (Testbed/MEDIA.md), and the newest builds an older major only with that
    # major's targeting packs. A full version pins that SDK; a shorter prefix the newest SDK of
    # its major. Written without a byte-order mark, which global.json does not need.
    $pinVersion = $probeMajor + '.0.100'
    $pinRollForward = 'latestFeature'
    if ($ExpectedSdkVersionPrefix -match '^\d+\.\d+\.\d+$') {
        $pinVersion = $ExpectedSdkVersionPrefix
        $pinRollForward = 'disable'
    }
    $pinJson = '{ "sdk": { "version": "' + $pinVersion + '", "rollForward": "' + $pinRollForward + '", "allowPrerelease": false } }'
    [System.IO.File]::WriteAllText((Join-Path $ProbeDir 'global.json'), $pinJson)

    # No PackageReference, deliberately. Everything this needs ships inside the SDK, so it
    # proves the toolchain WITHOUT the staged feed - which is what separates a broken SDK
    # from a missing feed on a machine that cannot reach nuget.org either way.
    Set-Content -LiteralPath $probeProj -Encoding UTF8 -Value @"
<Project Sdk="Microsoft.NET.Sdk">
  <PropertyGroup>
    <OutputType>Exe</OutputType>
    <TargetFramework>$probeTfm</TargetFramework>
    <PlatformTarget>x64</PlatformTarget>
    <ImplicitUsings>enable</ImplicitUsings>
    <Nullable>enable</Nullable>
  </PropertyGroup>
</Project>
"@
    Set-Content -LiteralPath $probeMain -Encoding UTF8 -Value @"
System.Console.WriteLine("$sentinel " + System.Environment.Version + " " + (System.Environment.Is64BitProcess ? "x64" : "x86"));
"@

    $probeSdk = Invoke-Dotnet -DotnetPath $DotnetPath -Arguments @('--version') -LogName 'probe-sdk' -TimeoutMinutes 5 -WorkingDirectory $ProbeDir
    Say ("  rung 2 sdk: " + ($probeSdk.Output.Trim() -split "`r?`n")[0] + "  (global.json: $pinVersion, rollForward $pinRollForward)")
    $run = Invoke-Dotnet -DotnetPath $DotnetPath -Arguments @('run', '--project', $probeProj, '-c', $Configuration) -LogName 'probe-run' -TimeoutMinutes 15 -WorkingDirectory $ProbeDir
    $sentinelSeen = $run.Output -match [regex]::Escape($sentinel)
    if ($sentinelSeen -and (Confirm-DotnetSucceeded $run $sentinelSeen 'dotnet run')) {
        $sentinelLine = ''
        foreach ($line in ($run.Output -split "`r?`n")) {
            if ($line -match [regex]::Escape($sentinel)) {
                $sentinelLine = $line.Trim()
                Say ("  rung 2 says: " + $sentinelLine)
            }
        }
        # Read the bitness off the sentinel line only. Build output mentions x86 for its own
        # reasons, and matching the whole transcript would fail a healthy machine.
        if ($sentinelLine -match 'x86') {
            Say '  FAIL rung 2: the probe ran as a 32-bit process.'
            $script:notes += 'A 32-bit host cannot open Search.CollatorDSO; the index tier would report a missing index on a healthy machine.'
        }
        else {
            Say "  OK   rung 2: the SDK restores, builds and runs $probeTfm offline."
            $ok = $true
        }
    }
    else {
        Say "  FAIL rung 2: the throwaway console project did not build and run (exit $(Format-DotnetExit $run), timed out: $($run.TimedOut))."
        Show-Tail $run.Output
        $script:notes += 'The SDK itself is not working. Nothing about the staged feed or the source can explain this one.'
    }

    if (-not $KeepProbe) {
        Remove-Item -LiteralPath $ProbeDir -Recurse -Force -ErrorAction SilentlyContinue
    }
    else {
        Say "  probe kept at $ProbeDir"
    }
    return $ok
}

# ---------------------------------------------------------------------------------------------
# Dry run.
# ---------------------------------------------------------------------------------------------
if (-not ($Execute -or $Verify)) {
    Assert-TestbedGuestIdentity -Why $GuestGuardWhy
    Say 'DRY RUN. Would:'
    Say "    check   $InstallerPath against a SHA-512 supplied with -ExpectedSha512"
    Say ("    run     " + (Split-Path -Leaf $InstallerPath) + ' ' + ($InstallerArguments -join ' '))
    foreach ($e in $MachineEnvironment) { Say ("    set     {0}={1}   # {2}" -f $e.Name, $e.Value, $e.Why) }
    Say "    write   $(Join-Path $SourceRoot $NuGetConfigName)  pointing at $OfflineFeed and clearing every other source"
    Say '    verify  four rungs: the SDK answers, it builds offline, the suite enumerates, one T1 class runs'
    Say ''
    Say 'Re-run with -ExpectedSha512 <hash> -Execute to install, or -Verify to test what is already here.'
    return
}

Assert-TestbedGuestIdentity -Why $GuestGuardWhy

# ---------------------------------------------------------------------------------------------
# Execute.
# ---------------------------------------------------------------------------------------------
if ($Execute) {
    Assert-Elevated $ElevatedWhy
    Say '== Execute =='

    $existing = Resolve-Dotnet
    $alreadyInstalled = $false
    if ($existing) {
        $probe = Invoke-Dotnet -DotnetPath $existing.Path -Arguments @('--list-sdks') -LogName 'list-sdks-pre' -TimeoutMinutes 5
        $listed = $probe.Output -match ('(?m)^' + [regex]::Escape($ExpectedSdkVersionPrefix))
        if ($listed -and (Confirm-DotnetSucceeded $probe $listed 'dotnet --list-sdks')) {
            $alreadyInstalled = $true
            Say "  already an SDK matching '$ExpectedSdkVersionPrefix' at $($existing.Path) - skipping the installer"
        }
    }

    if (-not $alreadyInstalled) {
        if (-not (Test-Path -LiteralPath $InstallerPath)) {
            throw @"
REFUSING TO RUN: no installer at $InstallerPath.

It is STAGED MEDIA, not an artefact - nothing in this repository produces it, the guest has no
network, and it must never be downloaded here. Testbed/MEDIA.md declares it; stage it on the
host, copy it in with Testbed/host/Copy-ToGuest.ps1, and pass -InstallerPath if you put it
somewhere else.
"@
        }

        if ([string]::IsNullOrWhiteSpace($ExpectedSha512)) {
            throw @"
REFUSING TO RUN: -ExpectedSha512 was not supplied.

This script is about to run an installer with SYSTEM rights on a machine that is rebuilt from
committed scripts, and there is deliberately no default hash to fall back on - see THE HASH IS
MANDATORY in the banner. Microsoft publishes a SHA-512 for every .NET installer on its download
page and in its release metadata; Testbed/host/Publish-LiveTierPayload.ps1 prints the hash of
the file you staged so the two can be compared in one line. Record it in Testbed/MEDIA.md.
"@
        }

        Say "  hashing $InstallerPath"
        $actual = (Get-FileHash -LiteralPath $InstallerPath -Algorithm SHA512).Hash
        $wanted = $ExpectedSha512.Trim().Replace('-', '').ToUpperInvariant()
        if ($actual -ne $wanted) {
            throw @"
REFUSING TO RUN: the staged installer is not the expected file.

  expected  $wanted
  actual    $actual
  file      $InstallerPath

A mismatch means "check the hash", not necessarily "the file is bad" - a newer patch release has
a different hash and a different name. Confirm which version you staged, take its published
SHA-512, and update Testbed/MEDIA.md so the next rebuilder is not doing this again.
"@
        }
        Say "  hash matches: $actual"

        $installLog = Join-Path (Split-Path -Parent $LogPath) 'dotnet-sdk-install.log'
        $arguments = $InstallerArguments + @('/log', $installLog)
        Say ("  running " + (Split-Path -Leaf $InstallerPath) + ' ' + ($arguments -join ' '))
        Say "  installer log: $installLog"

        # NEVER -Verb RunAs. UAC elevation takes the foreground even with a hidden window, which
        # this project has measured and banned outright (guest/Register-InteractiveTask.ps1).
        # The session is already elevated, asserted above, so the bundle needs no elevation of
        # its own.
        $installerArgs = @()
        foreach ($a in $arguments) {
            if ($a -match '\s') { $installerArgs += ('"' + $a + '"') } else { $installerArgs += $a }
        }
        $installer = Start-Process -FilePath $InstallerPath -ArgumentList $installerArgs -PassThru -NoNewWindow
        $null = $installer.Handle   # see Invoke-Dotnet: without this, ExitCode reads $null
        $exited = $installer.WaitForExit($InstallTimeoutMinutes * 60 * 1000)
        if ($exited) { $installer.WaitForExit() }
        if (-not $exited) {
            try { $installer.Kill() } catch { }
            throw "The installer did not finish within $InstallTimeoutMinutes minutes. Its own log is at $installLog; read that before re-running."
        }

        $code = $installer.ExitCode
        if ($code -eq $ExitOk) {
            Say '  installer exited 0'
        }
        elseif ($code -eq $ExitRebootRequired) {
            Say "  installer exited $ExitRebootRequired - SUCCESS, but Windows wants a reboot."
            Say '  THIS IS NOT A FAILURE. Finish the verification, then reboot the guest before'
            Say '  taking a checkpoint, so the checkpoint is of a settled machine.'
        }
        elseif ($null -eq $code) {
            # Assigned then thrown: PowerShell does NOT parse a multi-line parenthesised expression
            # after `throw` - it reports "Missing closing ')'". Measured 2026-09-17.
            $emptyCodeMessage = "The installer exit code came back EMPTY, which is not the same as a failure - "
            $emptyCodeMessage += "it is this script failing to read it. See the .Handle note in Invoke-Dotnet. "
            $emptyCodeMessage += "Check $installLog and run dotnet --list-sdks before assuming the install went wrong."
            throw $emptyCodeMessage
        }
        else {
            throw "The installer exited $code. Its own log is at $installLog; the failing line is usually near the end of it."
        }

        # -Wait on a bundle can return before the work is on disk. Poll for the artefact rather
        # than trusting the exit code on its own.
        $polled = [System.Diagnostics.Stopwatch]::StartNew()
        $dotnetExe = Join-Path $DotnetRoot 'dotnet.exe'
        while ($polled.Elapsed.TotalMinutes -lt 5 -and -not (Test-Path -LiteralPath $dotnetExe)) {
            Start-Sleep -Seconds 5
        }
        if (-not (Test-Path -LiteralPath $dotnetExe)) {
            throw "The installer reported $code but $dotnetExe does not exist. Read $installLog."
        }
        Say "  $dotnetExe is present"
    }

    foreach ($e in $MachineEnvironment) {
        [Environment]::SetEnvironmentVariable($e.Name, $e.Value, 'Machine')
        Set-Item -Path ("Env:\" + $e.Name) -Value $e.Value
        Say ("  set {0}={1}" -f $e.Name, $e.Value)
    }

    # The machine PATH the installer just wrote is not in THIS session's environment. Rebuild it
    # so the verification below resolves dotnet the same way a fresh session will.
    Update-SessionPath

    # The offline NuGet configuration. Written at the source root so it covers every project
    # under it, and only there - nothing machine-wide, so a guest that later gets a network is
    # not left with a crippled NuGet.
    if (Test-Path -LiteralPath $SourceRoot) {
        $configPath = Join-Path $SourceRoot $NuGetConfigName
        $feedForConfig = $OfflineFeed
        $configXml = @"
<?xml version="1.0" encoding="utf-8"?>
<!--
  WRITTEN BY Testbed/guest/Install-DotnetSdk.ps1. Not part of the repository - the host-side
  checkout has no NuGet.config and must not acquire one.

  THE GUEST HAS NO NETWORK. <clear/> is the load-bearing element: without it an inherited
  nuget.org source turns every restore into a timeout whose error names a network fault rather
  than a missing package, which is the wrong thing to go looking for. With it, a package that
  was not staged fails immediately and says which one.
-->
<configuration>
  <packageSources>
    <clear />
    <add key="testbed-offline" value="$feedForConfig" />
  </packageSources>
  <fallbackPackageFolders>
    <clear />
  </fallbackPackageFolders>
</configuration>
"@
        Set-Content -LiteralPath $configPath -Value $configXml -Encoding UTF8
        Say "  wrote $configPath -> $feedForConfig"
    }
    else {
        Say "  NOTE $SourceRoot does not exist, so no NuGet.config was written."
        Say '       The SDK is installed; the suite cannot be built until the source and the feed'
        Say '       are staged by Testbed/host/Publish-LiveTierPayload.ps1. Re-run -Execute after'
        Say '       copying them in, or write the config by hand.'
    }

    if ($SkipVerify) {
        Say ''
        Say 'VERDICT: INSTALLED'
        Say '  -SkipVerify: the installer finished and nothing was proven. Run -Verify before relying on it.'
        exit 0
    }
}

# ---------------------------------------------------------------------------------------------
# Verify. Four rungs, one verdict.
# ---------------------------------------------------------------------------------------------
Say ''
Say '== Verify =='

$verdict = $VerdictBroken
$notes = @()

$dotnet = Resolve-Dotnet
if (-not $dotnet) {
    Say "  FAIL no dotnet on PATH and none at $(Join-Path $DotnetRoot 'dotnet.exe')"
    $verdict = $VerdictSdkAbsent
    $notes += 'Nothing is installed. Run with -ExpectedSha512 <hash> -Execute.'
}
else {
    Say "  dotnet: $($dotnet.Path)   (found via $($dotnet.From))"
    if ($dotnet.From -eq 'DotnetRoot') {
        Say '  NOTE dotnet is NOT on this session PATH. That is expected immediately after an'
        Say '       install - a machine PATH edit is invisible to a shell that was already'
        Say '       running - and it clears on the next logon or the next scheduled task, which'
        Say '       gets a fresh environment block. If it persists into a NEW session, the'
        Say '       installer did not edit the machine PATH and nothing else here will notice.'
        $notes += 'dotnet resolved only by absolute path; re-run -Verify from a new session to confirm PATH.'
    }

    # --- rung 1: the SDK answers -------------------------------------------------------------
    $rung1 = $false
    $listSdks = Invoke-Dotnet -DotnetPath $dotnet.Path -Arguments @('--list-sdks') -LogName 'list-sdks' -TimeoutMinutes 5
    $sdkListed = $listSdks.Output -match ('(?m)^' + [regex]::Escape($ExpectedSdkVersionPrefix))
    if (-not (Confirm-DotnetSucceeded $listSdks $sdkListed 'dotnet --list-sdks')) {
        Say "  FAIL rung 1: dotnet --list-sdks exited $(Format-DotnetExit $listSdks)"
        Show-Tail $listSdks.Output
    }
    elseif (-not $sdkListed) {
        Say "  FAIL rung 1: no SDK matching '$ExpectedSdkVersionPrefix'. Installed:"
        Show-Tail $listSdks.Output
        $notes += "The wrong SDK is installed: nothing matches '$ExpectedSdkVersionPrefix'. A suite targets the .NET of its own major and does not build without an SDK of that major (Testbed/MEDIA.md)."
    }
    else {
        $info = Invoke-Dotnet -DotnetPath $dotnet.Path -Arguments @('--info') -LogName 'info' -TimeoutMinutes 5
        $ridListed = $info.Output -match '(?i)win-x64'
        $ridOk = ($ridListed -and (Confirm-DotnetSucceeded $info $ridListed 'dotnet --info'))
        if (-not $ridOk) {
            Say '  FAIL rung 1: --info does not report a win-x64 RID.'
            Show-Tail $info.Output
            $notes += 'x64 is not optional: both projects set PlatformTarget x64 and the index tier needs an x64 host for Search.CollatorDSO.'
        }
        else {
            foreach ($line in ($listSdks.Output -split "`r?`n")) {
                if ($line.Trim()) { Say ("  rung 1 sdk: " + $line.Trim()) }
            }
            Say '  OK   rung 1: a matching x64 SDK answers.'
            $rung1 = $true
        }
    }

    # --- rungs 3 and 4: the real suite --------------------------------------------------------
    $projectFull = Join-Path $SourceRoot $TestProject
    $configFull = Join-Path $SourceRoot $NuGetConfigName
    $missing = @()
    if (-not (Test-Path -LiteralPath $SourceRoot))   { $missing += "source at $SourceRoot" }
    elseif (-not (Test-Path -LiteralPath $projectFull)) { $missing += "test project at $projectFull" }
    if (-not (Test-Path -LiteralPath $OfflineFeed))  { $missing += "package feed at $OfflineFeed" }
    if (-not (Test-Path -LiteralPath $configFull))   { $missing += "$NuGetConfigName at $configFull (written by -Execute)" }

    # Rungs 3 and 4 first, where the suite is there and the SDK that builds it is the one asked for: it restores
    # offline, builds and runs a net<major> suite in an x64 process, which is all rung 2 shows and more. Rung 2
    # then runs only when they fail, to tell an SDK that does not work from a suite that does not build. Until
    # 2026-12-28 it ran first each time, half a minute of every live run on a full PC.
    $suiteFirst = $false
    if ($rung1 -and $missing.Count -eq 0) {
        $suiteSdk = Invoke-Dotnet -DotnetPath $dotnet.Path -Arguments @('--version') -LogName 'suite-sdk' -TimeoutMinutes 5 -WorkingDirectory $SourceRoot
        $suiteSdkVersion = ($suiteSdk.Output.Trim() -split "`r?`n")[0]
        $suiteFirst = $suiteSdkVersion.StartsWith($ExpectedSdkVersionPrefix)
        Say "  the suite builds with SDK $suiteSdkVersion$(if ($suiteFirst) { ", the one asked for: rung 2's probe runs only if rung 3 or 4 fails" })"
    }
    $rung2 = $false
    if ($rung1 -and -not $suiteFirst) { $rung2 = Test-SdkProbe $dotnet.Path }

    if (($suiteFirst -or $rung2) -and $missing.Count -eq 0) {
        $listTests = Invoke-Dotnet -DotnetPath $dotnet.Path `
            -Arguments @('test', $projectFull, '-c', $Configuration, '--list-tests') `
            -LogName 'list-tests' -TimeoutMinutes $BuildTimeoutMinutes -WorkingDirectory $SourceRoot

        # Discovery only. It executes nothing - and the suite has no MemberData or ClassData
        # anywhere, so there is no discovery-time data provider that could reach Outlook.
        $discovered = 0
        foreach ($line in ($listTests.Output -split "`r?`n")) {
            if ($line -match '^\s{2,}\S+\.\S+') { $discovered++ }
        }

        if ($discovered -le 0 -or -not (Confirm-DotnetSucceeded $listTests ($discovered -gt 0) 'dotnet test --list-tests')) {
            Say "  FAIL rung 3: dotnet test --list-tests exited $(Format-DotnetExit $listTests) and enumerated $discovered test(s)."
            Show-Tail $listTests.Output 40
            if ($listTests.Output -match '(?i)unable to load the service index|NU1301|no such host is known|nuget\.org') {
                $notes += 'The restore tried to reach the network. Check that NuGet.config really cleared the inherited sources and that every package the suite needs is in the staged feed.'
            }
            $verdict = $VerdictBroken
        }
        else {
            Say "  OK   rung 3: the suite enumerates - $discovered test(s) discovered."
            Say "       full listing: $($listTests.OutFile)"

            $filter = Get-SmokeFilter
            Say "  rung 4 filter: $filter"
            $smoke = Invoke-Dotnet -DotnetPath $dotnet.Path `
                -Arguments @('test', $projectFull, '-c', $Configuration, '--no-build', '--filter', $filter) `
                -LogName 'smoke' -TimeoutMinutes $BuildTimeoutMinutes -WorkingDirectory $SourceRoot

            $passed = 0
            $failed = 0
            $m = [regex]::Match($smoke.Output, '(?i)Failed:\s*(\d+),\s*Passed:\s*(\d+)')
            if ($m.Success) {
                $failed = [int]$m.Groups[1].Value
                $passed = [int]$m.Groups[2].Value
            }

            $smokeShown = ($m.Success -and $passed -gt 0 -and $failed -eq 0)
            if ($smokeShown -and (Confirm-DotnetSucceeded $smoke $smokeShown 'dotnet test')) {
                Say "  OK   rung 4: $passed test(s) executed and passed, 0 failed."
                $verdict = $VerdictTestReady
            }
            else {
                Say "  FAIL rung 4: exit $(Format-DotnetExit $smoke), passed $passed, failed $failed."
                Show-Tail $smoke.Output 40
                $verdict = $VerdictBroken
                $notes += "Discovery worked and execution did not. That is a test-host problem, not an SDK one - read $($smoke.OutFile)."
            }
        }
        if ($suiteFirst -and $verdict -ne $VerdictTestReady) { [void](Test-SdkProbe $dotnet.Path) }
    }
    elseif ($rung2) {
        Say '  SKIP rungs 3 and 4: the suite is not staged on this guest.'
        foreach ($m in $missing) { Say "       missing: $m" }
        $verdict = $VerdictSdkOnly
        $notes += 'Run Testbed/host/Publish-LiveTierPayload.ps1 on the host, copy Source.zip and NuGet.zip in with Testbed/host/Copy-ToGuest.ps1, expand them, then re-run -Execute (to write NuGet.config) and -Verify.'
    }
    elseif ($rung1) {
        $verdict = $VerdictBroken
    }
}

# ---------------------------------------------------------------------------------------------
Say ''
Say "VERDICT: $verdict"
switch ($verdict) {
    $VerdictTestReady {
        Say '  `dotnet test` builds, discovers and executes the suite on this guest.'
        Say '  The live tier itself still runs through the runbook and through'
        Say '  guest/Register-InteractiveTask.ps1: Outlook cannot start in session 0, so a tier'
        Say '  run driven over PowerShell Direct hangs rather than failing.'
    }
    $VerdictSdkOnly {
        Say '  The SDK is installed and working. The suite is not on this guest yet, so the thing'
        Say '  this script exists to enable has NOT been proven. That is a missing precondition,'
        Say '  not a fault.'
    }
    $VerdictSdkAbsent {
        Say '  No SDK. Nothing was proven and nothing was broken.'
    }
    $VerdictBroken {
        Say '  Something that should work does not. The rung that failed says which, and the'
        Say "  captured output is beside $LogPath."
    }
}
foreach ($n in $notes) { Say "  - $n" }

Say ''
Say 'REGISTRY AND EXIT CODES ARE NOT THE ANSWER HERE EITHER. The only claim this script makes is'
Say 'about the rungs it actually ran, listed above. It says nothing about whether the live tier passes,'
Say 'whether the tier profile is correct, or whether the mailbox guards are satisfied - those are'
Say 'the runbook, and they are proven by running it.'

if ($verdict -eq $VerdictTestReady) { exit 0 }
if ($verdict -eq $VerdictSdkOnly)   { exit 2 }
if ($verdict -eq $VerdictSdkAbsent) { exit 3 }
exit 1
