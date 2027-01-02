# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1
<#
.SYNOPSIS
    Installs the .NET SDK on a test guest from a staged installer, and proves that `dotnet test` can run the
    suite there.

.DESCRIPTION
    For a test guest only, in an elevated session. It refuses another user than -ExpectedUser, and a computer
    whose name does not start with -ExpectedComputerNamePrefix.

    The guest has no network and gets Windows and Office and nothing else. To run the suite it needs three
    things:

      1. the SDK, which this script installs from -InstallerPath;
      2. the source, at -SourceRoot: the suite is built on the guest;
      3. the NuGet packages, as a folder at -OfflineFeed. -Execute writes the NuGet.config that makes that
         folder the only source.

    Testbed/host/Publish-LiveTierPayload.ps1 makes 2 and 3. Testbed/MEDIA.md says where 1 comes from, with its
    SHA-512, which -Execute checks before it runs the file. It needs about 2.5 GB free on C:.

    Why an SDK and not a runner built on the host: what protects the mailboxes in a live run (the count of
    every store's mails, the list of stores a test may write to, the copy of the signatures, the sweep
    afterwards) lives in the suite's xUnit fixtures. Only `dotnet test` runs them.

    The .exe installer puts dotnet on the machine's PATH. A scheduled task gets its environment from there, and
    the live tests run from one.

    -Execute installs, sets two environment variables of the machine, writes the NuGet.config and then does
    what -Verify does. When an SDK that matches -ExpectedSdkVersionPrefix is there already, it skips the
    installer.

    -Verify tries what the SDK is needed for, in up to four rungs:

      1. The SDK answers: `dotnet --list-sdks` lists one that matches the prefix, and it is a 64-bit one. The
         index tests read the Search.CollatorDSO provider, which needs a 64-bit process.
      2. It builds offline: a throwaway console project without any package is restored, built and run by that
         very SDK, which a global.json beside it names. So a broken SDK is told from a missing package folder.
      3. The suite lists its tests: `dotnet test --list-tests` restores from -OfflineFeed, builds every project
         and asks xUnit what there is.
      4. A test runs: one small class that touches no Outlook, no store and no file.

    When the suite is there and builds with the SDK asked for, 3 and 4 go first, and 2 runs only when one of
    them fails.

    The verdict is the last thing it prints, and the exit code:

      TEST-READY  0   `dotnet test` builds, lists and runs the suite here. Whether the live tests pass is
                      another question: they need the guest's settings file and a run in session 1.
      SDK-ONLY    2   the SDK works, and the suite or its packages are not there
      SDK-ABSENT  3   no dotnet
      BROKEN      1   a rung failed
      INSTALLED   0   only with -SkipVerify: installed, nothing proven

    Rung 4 runs tests on a machine with an Outlook profile. So its filter always holds Category!=Live, and the
    script refuses a -SmokeTestFilter that is empty or names Live. Nothing here starts Outlook or opens a store.

    For a second SDK beside the first, run this once per SDK with its own installer and hash, and with its exact
    version as the prefix ('10.0.404'); a prefix of '10.' would be met by any .NET 10 SDK that is there.

    There is no -Uninstall: go back to the checkpoint.

.PARAMETER InstallerPath
    The staged installer on the guest. It is never downloaded here.

.PARAMETER ExpectedSha512
    Microsoft's published SHA-512 of that file (Testbed/MEDIA.md). -Execute refuses without it when it has to
    install: a hash that travels with the file it checks proves nothing.

.PARAMETER ExpectedSdkVersionPrefix
    What `dotnet --list-sdks` must show: '11.' accepts any .NET 11 SDK, '10.0.404' only that one. Its first
    number is also the .NET version that rung 2 builds for.

.PARAMETER DotnetRoot
    Where the installer puts dotnet. Used only while dotnet is not on this session's PATH yet: a shell that
    was running already does not see the change.

.PARAMETER SourceRoot
    The repository's source on the guest, for rungs 3 and 4.

.PARAMETER OfflineFeed
    The folder of .nupkg files, for rungs 3 and 4.

.PARAMETER TestProject
    The test project, relative to -SourceRoot.

.PARAMETER SmokeTestFilter
    The class that rung 4 runs. Category!=Live is always added to it.

.PARAMETER Configuration
    Release, as a live run builds the suite, or Debug.

.PARAMETER ProbeDir
    Where rung 2 writes its throwaway project. Removed afterwards unless -KeepProbe.

.PARAMETER ExpectedUser
    The users this runs for. The default is the guard: do not widen it.

.PARAMETER ExpectedComputerNamePrefix
    What the computer's name must start with. Testbed/host/New-AnswerFile.ps1 makes a guest's name by putting
    'OAI-' in place of 'OutlookAI-'.

.PARAMETER InstallTimeoutMinutes
    The limit on the installer.

.PARAMETER BuildTimeoutMinutes
    The limit on each of rungs 3 and 4.

.PARAMETER Execute
    Install. Without -Execute and -Verify the script says what it would do and changes nothing.

.PARAMETER Verify
    Run the rungs above and give the verdict. It writes its log, the throwaway project and the suite's build.

.PARAMETER SkipVerify
    With -Execute: stop after the install, without the rungs. For a guest whose clock is frozen, where every
    second between the restore and the next checkpoint moves the moment it is frozen at: take the checkpoint
    first, then run -Verify.

.PARAMETER KeepProbe
    Leave rung 2's project behind.

.PARAMETER LogPath
    The transcript. What dotnet printed is written beside it.

.EXAMPLE
    .\Install-DotnetSdk.ps1

    Says what it would do.

.EXAMPLE
    .\Install-DotnetSdk.ps1 -ExpectedSha512 <hash> -Execute

.EXAMPLE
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

# The .NET version the prefix names: what rung 2 builds its project for (net<major>.0-windows), and pins.
$probeMajor = ''
if ($ExpectedSdkVersionPrefix -match '^(\d+)\.') { $probeMajor = $Matches[1] }
if (-not $probeMajor) {
    throw "REFUSING TO RUN: -ExpectedSdkVersionPrefix is '$ExpectedSdkVersionPrefix'. It must begin with a major version and a dot - '11.' for any .NET 11 SDK, '10.0.404' for that one."
}

# ---- What this script writes or runs ----

# No window and no restart: on a guest that nobody watches, an installer's window hangs the run.
$InstallerArguments = @('/install', '/quiet', '/norestart')

# 3010 is a success that wants a restart.
$ExitOk = 0
$ExitRebootRequired = 3010

# Machine-wide, for the .NET command line: no telemetry, and no first-run banner in output that is parsed.
$MachineEnvironment = @(
    @{ Name = 'DOTNET_CLI_TELEMETRY_OPTOUT'; Value = '1'; Why = 'No telemetry. The guest has no network; an attempt is a delay, not a send.' }
    @{ Name = 'DOTNET_NOLOGO';               Value = '1'; Why = 'No first-run banner in output this script parses.' }
)

# The NuGet configuration that -Execute writes at the source root.
$NuGetConfigName = 'NuGet.config'

# The verdicts.
$VerdictSdkAbsent = 'SDK-ABSENT'
$VerdictSdkOnly   = 'SDK-ONLY'
$VerdictTestReady = 'TEST-READY'
$VerdictBroken    = 'BROKEN'

# travels-alone: Testbed/README.md sections 1 and 1c copy this script to a fresh machine on its own.
# It puts the SDK there before anything else is staged, so it holds its own copies of the shared helpers it
# needs, which Tools/Checks/check-powershell-51.ps1, check 4, holds identical to those of ScriptHelpers.ps1.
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

# The guard is the first call on every path, -Verify included: that builds in the source root and runs tests.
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

# The guest may have an Outlook profile, so Category!=Live is added here, where no parameter can take it away.
function Get-SmokeFilter {
    if ([string]::IsNullOrWhiteSpace($SmokeTestFilter)) {
        throw 'REFUSING TO RUN: -SmokeTestFilter is empty. An empty filter would run the whole suite, live tier included, against whatever mailbox this guest is pointed at.'
    }
    if ($SmokeTestFilter -match '(?i)live') {
        throw "REFUSING TO RUN: -SmokeTestFilter is '$SmokeTestFilter', which names Live. Rung 4 is a smoke test, not a tier run; the live tier runs through the runbook, with its fixtures, never from here."
    }
    return "Category!=Live&FullyQualifiedName~$SmokeTestFilter"
}

# Runs dotnet with its output in files, which are read back afterwards. Never through a pipe: a build's child
# process can hold a pipe open long after the build has ended, and then the time limit never fires. MSBuild's
# workers do not stay behind either: they would end up in a checkpoint of the guest.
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
    # Nor does the compiler server (VBCSCompiler), which lives on for ten idle minutes and holds this tree when
    # the next run renames it.
    $env:UseSharedCompilation = 'false'
    $env:DOTNET_CLI_TELEMETRY_OPTOUT = '1'
    $env:DOTNET_NOLOGO = '1'

    # Start-Process joins the arguments with spaces and quotes nothing, so a path with a space in it would
    # become two arguments.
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
    # Read .Handle before waiting. Without that, the object Start-Process returns has nothing left to read the
    # exit code from once the process has ended, and ExitCode is $null.
    $null = $process.Handle
    $exited = $process.WaitForExit($TimeoutMinutes * 60 * 1000)
    # The call without a limit waits until the redirected output is written out.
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

# Whether a dotnet call did what a rung asks: exit code 0, or no exit code while the output itself shows the
# work was done ($OutputProves). A process that ends before its .Handle is read leaves no code, which happens on
# a host whose processors are all busy. The output then decides, and without that proof it is a failure; a call
# over its time limit always is one. Process.Start would keep the code, but needs pipes: see Invoke-Dotnet.
function Test-DotnetSucceeded {
    param($Result, [bool] $OutputProves)
    if ($null -eq $Result -or $Result.TimedOut) { return $false }
    if ('' -eq [string]$Result.ExitCode) { return $OutputProves }
    return ($Result.ExitCode -eq 0)
}

# A dotnet call's exit code for a message, or "(unread)": an empty code must not read as a command that failed.
function Format-DotnetExit($Result) {
    if ($null -eq $Result -or '' -eq [string]$Result.ExitCode) { return '(unread)' }
    return ('{0}' -f $Result.ExitCode)
}

# Says so when a rung passes on its output alone.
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

# dotnet from the PATH first, as every other caller on this guest finds it, and then from -DotnetRoot. Which of
# the two answered is reported: Testbed/host/Invoke-LiveTierOnGuest.ps1 reads it, to know whether the PATH shows
# the SDK.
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

# Rung 2: the SDK that the prefix names restores, builds and runs a throwaway project offline, with no package.
# $true when it does. Why it did not goes to the notes.
function Test-SdkProbe([string] $DotnetPath) {
    $ok = $false
    if (Test-Path -LiteralPath $ProbeDir) { Remove-Item -LiteralPath $ProbeDir -Recurse -Force }
    New-Item -ItemType Directory -Path $ProbeDir -Force | Out-Null

    $sentinel = 'OUTLOOKAI-SDK-PROBE-OK'
    $probeProj = Join-Path $ProbeDir 'SdkProbe.csproj'
    $probeMain = Join-Path $ProbeDir 'Program.cs'
    $probeTfm = 'net' + $probeMajor + '.0-windows'

    # A full version pins that SDK, a shorter prefix the newest one of its .NET version. Without this file the
    # newest SDK on the guest would build, and it builds for an older .NET only with that one's packs.
    $pinVersion = $probeMajor + '.0.100'
    $pinRollForward = 'latestFeature'
    if ($ExpectedSdkVersionPrefix -match '^\d+\.\d+\.\d+$') {
        $pinVersion = $ExpectedSdkVersionPrefix
        $pinRollForward = 'disable'
    }
    $pinJson = '{ "sdk": { "version": "' + $pinVersion + '", "rollForward": "' + $pinRollForward + '", "allowPrerelease": false } }'
    [System.IO.File]::WriteAllText((Join-Path $ProbeDir 'global.json'), $pinJson)

    # No package, so that this tests the SDK alone and not the folder of packages.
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
        # Only in the program's own line: the output of a build mentions x86 for its own reasons.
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

# ---- Dry run ----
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

# ---- Execute ----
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

        # Never with -Verb RunAs: that takes the keyboard focus, even with a hidden window. The session is
        # elevated already.
        $installerArgs = @()
        foreach ($a in $arguments) {
            if ($a -match '\s') { $installerArgs += ('"' + $a + '"') } else { $installerArgs += $a }
        }
        $installer = Start-Process -FilePath $InstallerPath -ArgumentList $installerArgs -PassThru -NoNewWindow
        $null = $installer.Handle   # as in Invoke-Dotnet: without this, ExitCode reads $null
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
            # Put together first: PowerShell does not parse an expression in brackets over several lines after
            # throw.
            $emptyCodeMessage = "The installer exit code came back EMPTY, which is not the same as a failure - "
            $emptyCodeMessage += "it is this script failing to read it. See the .Handle note in Invoke-Dotnet. "
            $emptyCodeMessage += "Check $installLog and run dotnet --list-sdks before assuming the install went wrong."
            throw $emptyCodeMessage
        }
        else {
            throw "The installer exited $code. Its own log is at $installLog; the failing line is usually near the end of it."
        }

        # The installer can end before its work is on the disk, so wait for the file.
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

    # This session does not see the PATH that the installer wrote. Built again from the registry, it finds dotnet
    # as a new session will.
    Update-SessionPath

    # At the source root, so that it covers every project below it and nothing else on the machine.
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

# ---- Verify ----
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

    # --- rung 1: the SDK answers ---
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

    # --- rungs 3 and 4: the real suite ---
    $projectFull = Join-Path $SourceRoot $TestProject
    $configFull = Join-Path $SourceRoot $NuGetConfigName
    $missing = @()
    if (-not (Test-Path -LiteralPath $SourceRoot))   { $missing += "source at $SourceRoot" }
    elseif (-not (Test-Path -LiteralPath $projectFull)) { $missing += "test project at $projectFull" }
    if (-not (Test-Path -LiteralPath $OfflineFeed))  { $missing += "package feed at $OfflineFeed" }
    if (-not (Test-Path -LiteralPath $configFull))   { $missing += "$NuGetConfigName at $configFull (written by -Execute)" }

    # These go first where the suite is there and builds with the SDK asked for: they show everything that rung 2
    # shows, and more. Rung 2 then only tells an SDK that does not work from a suite that does not build.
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

        # This lists the tests and runs none.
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
