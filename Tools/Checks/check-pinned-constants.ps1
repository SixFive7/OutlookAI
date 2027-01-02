# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1
<#
.SYNOPSIS
    Fails when two files that must agree about a value have stopped agreeing.

.DESCRIPTION
    Some values in this repository exist twice, because the two sides are written in languages that
    cannot see each other: C# and MSBuild XML, C# and Inno Setup's Pascal, C# and a PowerShell
    script, C# and Markdown. This script compares the two.

    Some checks have the opposite shape: they hold that a thing stands in one place only, or that a
    guard no compiler sees is still there, such as the one in OutlookAI.csproj that keeps a
    command-line build from registering the add-in. Typing the value again, or deleting the guard,
    compiles and breaks nothing at once.

    It reads the sources as text: it cannot compile the add-in (net48/VSTO) and cannot run Inno
    Setup. So every check also holds that it found both sides, because a pattern that stops matching
    would otherwise make a check that always passes.

    A check's number is its name: the code and the documents cite it. So a number that is missing here
    is not given to another check.

.PARAMETER RepoRoot
    Repository root. Defaults to two levels above this script.

.PARAMETER ExpectedSigningThumbprint
    Optional. When given (Tools/Publish-Release.ps1 passes the certificate it is about to sign
    the release with), both pinned copies of the thumbprint must also match this.
#>
[CmdletBinding()]
param(
    [string] $RepoRoot,
    [string] $ExpectedSigningThumbprint
)
# Defaults that need $PSScriptRoot are set here: Windows PowerShell 5.1 leaves it empty while param()
# defaults are evaluated under -File.
if (-not $PSBoundParameters.ContainsKey('RepoRoot')) { $RepoRoot = (Split-Path -Parent (Split-Path -Parent $PSScriptRoot)) }

$ErrorActionPreference = 'Stop'

$script:Failures = @()
$script:Checks = 0

function Fail([string] $invariant, [string] $detail) {
    $script:Failures += "$invariant`n    $detail"
}

function Pass([string] $invariant, [string] $detail) {
    Write-Host "  OK   $invariant - $detail"
}

# Get-TypeSource, and the reason there is one file of helpers.
. (Join-Path $PSScriptRoot '..\..\Testbed\guest\ScriptHelpers.ps1')

function Read-Source([string] $relativePath) {
    $full = Join-Path $RepoRoot $relativePath
    if (-not (Test-Path $full)) {
        Fail "file present" "$relativePath does not exist (did it move? this check now proves nothing)"
        return $null
    }
    return Get-Content -LiteralPath $full -Raw
}

# As Read-Source, but the whole type where the file is C#: what is looked for may stand in any of the type's files.
function Read-Type([string] $relativePath) {
    if (-not $relativePath.EndsWith('.cs')) { return (Read-Source $relativePath) }
    try { return (Get-TypeSource (Join-Path $RepoRoot $relativePath)) }
    catch { Fail "type present" "$($_.Exception.Message) This check now proves nothing."; return $null }
}

# One capture group, or a failure naming the file, so that a pattern which stopped matching cannot pass
# as a check that found nothing wrong.
function Get-Pinned([string] $relativePath, [string] $pattern, [string] $what) {
    $text = Read-Type $relativePath
    if ($null -eq $text) { return $null }
    $m = [regex]::Match($text, $pattern)
    if (-not $m.Success) {
        Fail $what "could not find it in $relativePath - the file changed shape and this check no longer proves anything. Pattern: $pattern"
        return $null
    }
    return $m.Groups[1].Value
}

function Get-PinnedAll([string] $relativePath, [string] $pattern, [string] $what) {
    $text = Read-Type $relativePath
    if ($null -eq $text) { return $null }
    # Not named $Matches, which is PowerShell's own automatic variable.
    $found = [regex]::Matches($text, $pattern)
    if ($found.Count -eq 0) {
        Fail $what "found no matches in $relativePath - the file changed shape and this check no longer proves anything. Pattern: $pattern"
        return $null
    }
    return @($found | ForEach-Object { $_.Groups[1].Value })
}

Write-Host "Checking cross-file invariants under $RepoRoot"
Write-Host ""

# ---------------------------------------------------------------------------------------------
# 1. Installer signing certificate.
#    UpdateService.ExpectedCertThumbprint == csproj ManifestCertificateThumbprint.
#    After a change of certificate, a wrong csproj half fails the build, but a wrong C# half says nothing:
#    every installed copy refuses every new installer as "not signed by the expected OutlookAI
#    certificate", and auto-update stops everywhere.
# ---------------------------------------------------------------------------------------------
$script:Checks++
$csThumb = Get-Pinned 'Services/UpdateService.cs' `
    'ExpectedCertThumbprint\s*=\s*"([0-9A-Fa-f]{40})"' 'signing thumbprint (UpdateService.cs)'
$projThumb = Get-Pinned 'OutlookAI.csproj' `
    '<ManifestCertificateThumbprint>\s*([0-9A-Fa-f]{40})\s*</ManifestCertificateThumbprint>' 'signing thumbprint (OutlookAI.csproj)'
if ($csThumb -and $projThumb) {
    if ($csThumb -ine $projThumb) {
        Fail "signing thumbprint pin" "UpdateService.ExpectedCertThumbprint is $csThumb but OutlookAI.csproj ManifestCertificateThumbprint is $projThumb. Rotating the signing certificate must change BOTH - the updater's copy fails closed and silently, so every installed copy would stop auto-updating with no error anyone sees."
    } else {
        Pass "signing thumbprint pin" $csThumb
    }
}
if ($ExpectedSigningThumbprint) {
    $script:Checks++
    if ($csThumb -and ($csThumb -ine $ExpectedSigningThumbprint)) {
        Fail "signing thumbprint matches the certificate in use" "the certificate being signed with is $ExpectedSigningThumbprint, but the shipped updater pins $csThumb. Every installer produced from this build would be rejected by every installed copy."
    } elseif ($csThumb) {
        Pass "signing thumbprint matches the certificate in use" $ExpectedSigningThumbprint
    }
}

# ---------------------------------------------------------------------------------------------
# 2. Installer mutex.
#    InstallerRunning.MutexName == Installer.iss SetupMutex, the name by which the add-in, the mail server
#    and the updater's launcher see that setup runs. With two names the add-in starts its work during a
#    silent update, while the installer ends its processes, and no error says so.
# ---------------------------------------------------------------------------------------------
$script:Checks++
$csMutex = Get-Pinned 'McpServer/OutlookAI.Core/AddIn/InstallerRunning.cs' `
    'MutexName\s*=\s*"([^"]+)"' 'installer mutex (InstallerRunning.cs)'
$issMutex = Get-Pinned 'Installer.iss' `
    '(?m)^\s*SetupMutex\s*=\s*(\S+)\s*$' 'installer mutex (Installer.iss)'
if ($csMutex -and $issMutex) {
    if ($csMutex -cne $issMutex) {
        Fail "installer mutex name" "InstallerRunning.MutexName is '$csMutex' but Installer.iss SetupMutex is '$issMutex'. The add-in and the mail server would no longer see a running installer."
    } else {
        Pass "installer mutex name" $csMutex
    }
}

# ---------------------------------------------------------------------------------------------
# 3. Auto-updater download cap.
#    UpdateService.MaxDownloadBytes == the release script's installer-size gate. An installer over the
#    cap stops auto-update on every installed copy without a word, so the gate has to refuse it.
# ---------------------------------------------------------------------------------------------
$script:Checks++
$capMb = Get-Pinned 'Services/UpdateService.cs' `
    'MaxDownloadBytes\s*=\s*(\d+)L?\s*\*\s*1024\s*\*\s*1024' 'download cap (UpdateService.cs)'
$gateMb = Get-Pinned 'Tools/Publish-Release.ps1' `
    '\$InstallerCapMB\s*=\s*(\d+)' 'download cap (Publish-Release.ps1 gate)'
if ($capMb -and $gateMb) {
    if ([int]$capMb -ne [int]$gateMb) {
        Fail "installer size cap" "UpdateService.MaxDownloadBytes is ${capMb} MB but Tools/Publish-Release.ps1 refuses installers over ${gateMb} MB. The release gate must refuse exactly what the updater refuses."
    } else {
        Pass "installer size cap" "$capMb MB"
    }
}

# ---------------------------------------------------------------------------------------------
# 4. The Office version.
#    OfficeSettingKeys.OfficeVersion == the one version Installer.iss writes a resiliency exemption
#    for. An exemption under another version is one Outlook never reads.
# ---------------------------------------------------------------------------------------------
$script:Checks++
$officeVersion = Get-Pinned 'McpServer/OutlookAI.Core/AddIn/OfficeSettingKeys.cs' `
    'OfficeVersion\s*=\s*"([^"]+)"' 'Office version (OfficeSettingKeys.cs)'
$issVersions = Get-PinnedAll 'Installer.iss' `
    'Software\\Microsoft\\Office\\([0-9]+\.[0-9]+)\\Outlook\\Resiliency\\DoNotDisableAddinList' 'Office version (Installer.iss)'
if ($officeVersion -and $issVersions) {
    $right = (@($issVersions) | Sort-Object -Unique) -join ','
    if ($officeVersion -ne $right) {
        Fail "Office version" "OfficeSettingKeys.OfficeVersion is $officeVersion but Installer.iss writes the resiliency exemption for {$right}. Outlook reads it under its own version alone."
    } else {
        Pass "Office version" $officeVersion
    }
}

# ---------------------------------------------------------------------------------------------
# 8. The mail server's private .NET runtime.
#    Four files name the same runtime, and no compiler sees more than one of them:
#      * ServerDotnetRuntime.Version - the version setup's helper installs, and the one the add-in looks
#        for - must have the major of the target framework of both shipped executables,
#        OutlookAI.McpServer and OutlookAI.ComHost: their runtimeconfig asks for that major and no
#        other, so a private copy of another major is one they never use;
#      * McpServer/Directory.Build.props' AppHostRelativeDotNet must be ..\..\ and
#        ServerDotnetRuntime.FolderName - the folder setup fills, seen from {app}\McpServer - and
#        AppHostDotNetSearch must look there first;
#      * Installer.iss's [UninstallDelete] must delete that folder, in {localappdata}\OutlookAI;
#      * and the manual download page setup names must be that major's.
#    That search is the installed server's alone. The group that sets it must also say
#    '$(SelfContained)' != 'true', so that a self-contained publish - the test guests' copy, from
#    Testbed/host/Publish-GuestPayload.ps1, whose runtime sits beside it - keeps the default search:
#    with this one it would take the machine-wide .NET, which cannot run it. And no script may set
#    AppHostDotNetSearch or AppHostRelativeDotNet with -p: on a command line: a global property reaches
#    the COM host's project too, and the server's publish then leaves OutlookAI.ComHost.exe out.
#    No mismatch shows where it is made: the server falls back to a machine-wide runtime or to none, the
#    uninstaller leaves the runtime behind, or the page is that of the wrong .NET.
# ---------------------------------------------------------------------------------------------
$script:Checks++
$runtimeVersion = Get-Pinned 'McpServer/OutlookAI.Core/AddIn/ServerDotnetRuntime.cs' `
    'public const string Version = "([^"]+)";' 'private runtime version (ServerDotnetRuntime.cs)'
$runtimeFolder = Get-Pinned 'McpServer/OutlookAI.Core/AddIn/ServerDotnetRuntime.cs' `
    'public const string FolderName = "([^"]+)";' 'private runtime folder (ServerDotnetRuntime.cs)'
$serverTfm = Get-Pinned 'McpServer/OutlookAI.McpServer/OutlookAI.McpServer.csproj' `
    '<TargetFramework>net(\d+)\.0-windows</TargetFramework>' 'target framework (OutlookAI.McpServer.csproj)'
$comHostTfm = Get-Pinned 'McpServer/OutlookAI.ComHost/OutlookAI.ComHost.csproj' `
    '<TargetFramework>net(\d+)\.0-windows</TargetFramework>' 'target framework (OutlookAI.ComHost.csproj)'
$relativeDotnet = Get-Pinned 'McpServer/Directory.Build.props' `
    '<AppHostRelativeDotNet>([^<]+)</AppHostRelativeDotNet>' 'apphost runtime folder (McpServer/Directory.Build.props)'
$dotnetSearch = Get-Pinned 'McpServer/Directory.Build.props' `
    '<AppHostDotNetSearch>([^<]+)</AppHostDotNetSearch>' 'apphost runtime search (McpServer/Directory.Build.props)'
$issUrl = Get-Pinned 'Installer.iss' `
    '(?m)^\s*#define\s+ServerRuntimeManualUrl\s+"([^"]+)"' 'runtime download URL (Installer.iss)'
$uninstallText = Read-Source 'Installer.iss'
if ($runtimeVersion -and $runtimeFolder -and $serverTfm -and $comHostTfm -and $relativeDotnet -and $dotnetSearch -and $null -ne $uninstallText -and $issUrl) {
    $major = $runtimeVersion.Split('.')[0]
    $problems = @()
    if ($serverTfm -ne $major -or $comHostTfm -ne $major) {
        $problems += "ServerDotnetRuntime.Version is $runtimeVersion, but OutlookAI.McpServer targets net$serverTfm.0 and OutlookAI.ComHost net$comHostTfm.0: their runtimeconfig asks for their own major, and a private runtime of another is one they never start on."
    }
    if ($relativeDotnet -cne ('..\..\' + $runtimeFolder)) {
        $problems += "AppHostRelativeDotNet is '$relativeDotnet', not '..\..\$runtimeFolder': from {app}\McpServer the apphost would look somewhere setup never puts the runtime."
    }
    if (-not ($dotnetSearch -split ';')[0].Trim().Equals('AppRelative', [System.StringComparison]::Ordinal)) {
        $problems += "AppHostDotNetSearch is '$dotnetSearch': the apphost must look in the private runtime folder first, or a machine-wide .NET shadows the copy setup installed."
    }
    $uninstallLine = '(?m)^Type:\s*filesandordirs;\s*Name:\s*"\{localappdata\}\\OutlookAI\\' + [regex]::Escape($runtimeFolder) + '"\s*$'
    if ($uninstallText -notmatch '(?m)^\[UninstallDelete\]' -or $uninstallText -notmatch $uninstallLine) {
        $problems += "Installer.iss's [UninstallDelete] does not delete {localappdata}\OutlookAI\${runtimeFolder}: an uninstall would leave the private runtime behind."
    }
    $page = 'https://dotnet.microsoft.com/download/dotnet/' + $major + '.0'
    if ($issUrl -cne $page) {
        $problems += "the manual download page is '$issUrl', not '$page', the page of .NET $major."
    }
    # The one group that sets the search: the server's, and never a self-contained publish's.
    $propsText = Read-Source 'McpServer/Directory.Build.props'
    $searchGroups = @()
    if ($null -ne $propsText) {
        try {
            $propsXml = New-Object System.Xml.XmlDocument
            $propsXml.LoadXml($propsText)
            $searchGroups = @($propsXml.SelectNodes('/Project/PropertyGroup[AppHostDotNetSearch or AppHostRelativeDotNet]'))
        } catch {
            $problems += "McpServer/Directory.Build.props does not read as XML ($($_.Exception.Message)), so the condition on the apphost search cannot be checked."
        }
    }
    $searchCondition = '^\s*''\$\(MSBuildProjectName\)''\s*==\s*''OutlookAI\.McpServer''\s+and\s+''\$\(SelfContained\)''\s*!=\s*''true''\s*$'
    if ($searchGroups.Count -ne 1) {
        $problems += "McpServer/Directory.Build.props sets the apphost search in $($searchGroups.Count) property groups: one must, the server's, holding both AppHostDotNetSearch and AppHostRelativeDotNet."
    } else {
        $searchGroup = $searchGroups[0]
        if ($null -eq $searchGroup.SelectSingleNode('AppHostDotNetSearch') -or $null -eq $searchGroup.SelectSingleNode('AppHostRelativeDotNet')) {
            $problems += 'McpServer/Directory.Build.props sets AppHostDotNetSearch and AppHostRelativeDotNet in different groups: one condition must cover both.'
        }
        $searchGroupCondition = $searchGroup.GetAttribute('Condition')
        if ($searchGroupCondition -notmatch $searchCondition) {
            $problems += 'the group that sets the apphost search has Condition="' + $searchGroupCondition + '", not "''$(MSBuildProjectName)'' == ''OutlookAI.McpServer'' and ''$(SelfContained)'' != ''true''": a self-contained publish - the guests'' copy, from Testbed/host/Publish-GuestPayload.ps1 - would take the machine-wide .NET, which cannot run it.'
        }
    }
    # No script may set either property on a command line. Read is every .ps1 but those under
    # dot-directories (a git worktree under .claude, .work) and build output.
    $scriptRoots = @(Get-ChildItem -LiteralPath $RepoRoot -Directory | Where-Object { $_.Name -notlike '.*' -and $_.Name -ne 'bin' -and $_.Name -ne 'obj' })
    $scriptFiles = @(Get-ChildItem -LiteralPath $RepoRoot -Filter '*.ps1' -File) + @($scriptRoots | ForEach-Object { Get-ChildItem -LiteralPath $_.FullName -Filter '*.ps1' -File -Recurse -ErrorAction SilentlyContinue })
    $scriptsRead = 0
    foreach ($scriptFile in $scriptFiles) {
        $relativeScript = $scriptFile.FullName.Substring($RepoRoot.Length).TrimStart('\', '/').Replace('\', '/')
        if (@($relativeScript -split '/' | Where-Object { $_ -like '.*' -or $_ -eq 'bin' -or $_ -eq 'obj' }).Count -gt 0) { continue }
        $scriptsRead++
        $lineNumber = 0
        foreach ($line in [System.IO.File]::ReadAllLines($scriptFile.FullName)) {
            $lineNumber++
            if ($line -match '^\s*#') { continue }
            if ($line -match '(^|[\s''"(,])[-/]{1,2}p(roperty)?:\s*AppHost(DotNetSearch|RelativeDotNet)\b') {
                $problems += "${relativeScript}:$lineNumber sets the apphost search on a command line: a global property reaches the COM host's project too, and the server's publish then leaves OutlookAI.ComHost.exe out. A self-contained publish needs none, since the props skip their search for it."
            }
        }
    }
    if ($scriptsRead -eq 0) {
        $problems += "no .ps1 found under $RepoRoot to read for an apphost search set on a command line: that half of the check proves nothing."
    }
    if ($problems.Count -gt 0) {
        Fail "private .NET runtime" ($problems -join ' ')
    } else {
        Pass "private .NET runtime" "$runtimeVersion in {localappdata}\OutlookAI\$runtimeFolder, net$major.0, $dotnetSearch for the installed server alone, not a self-contained publish; none of $scriptsRead scripts sets it on a command line"
    }
}

# ---------------------------------------------------------------------------------------------
# 10. Failures raised inside the COM host.
#     Every exception type thrown by the code behind the IOutlookSession contract must be a
#     `case nameof(...)` in ComHostErrorMapper's switch.
#
#     The COM host is a child process, so an exception cannot pass to the server by itself: the child
#     writes it as four fields, and the parent rebuilds the exception from that switch. A type the switch
#     does not name arrives as ComHostRemoteException, and every layer that decides by exception type
#     misses it: OutlookTools.GuardAsync, which picks the advice an agent reads, and ComGateway, which
#     rebuilds its connection on a COMException. A new `throw new SomeException(...)` in the COM layer
#     compiles all the same.
#
#     Core/Com and Core/Text are what runs behind the contract, and ComHost/Host is the dispatch that
#     calls it. ComHost/Protocol is left out, because nothing it throws travels to the parent: a stream
#     out of step ends the host. A response too large to send reaches the parent as an error whose type
#     name the serve loop writes itself, so there is no `throw new` to find for it.
# ---------------------------------------------------------------------------------------------
$script:Checks++
$comHostSourceDirs = @(
    'McpServer/OutlookAI.Core/Com',
    'McpServer/OutlookAI.Core/Text',
    'McpServer/OutlookAI.ComHost/Host')

$thrownTypes = New-Object System.Collections.Generic.HashSet[string]
$comHostFilesScanned = 0
foreach ($dir in $comHostSourceDirs) {
    $fullDir = Join-Path $RepoRoot $dir
    if (-not (Test-Path $fullDir)) {
        Fail "COM host failure types" "$dir does not exist (did it move? this check now proves nothing)"
        continue
    }

    foreach ($file in @(Get-ChildItem -LiteralPath $fullDir -Filter '*.cs' -File)) {
        $comHostFilesScanned++
        $source = Get-Content -LiteralPath $file.FullName -Raw
        foreach ($m in [regex]::Matches($source, 'throw\s+new\s+([A-Za-z_][A-Za-z0-9_.]*)\s*\(')) {
            # A type is written with and without its namespace, so the last part of the name is
            # compared, which is also what nameof() gives on the other side.
            $null = $thrownTypes.Add(($m.Groups[1].Value -split '\.')[-1])
        }
    }
}

$mapperCases = Get-PinnedAll 'McpServer/OutlookAI.ComHost/Supervision/ComHostErrorMapper.cs' `
    'case nameof\(([A-Za-z_][A-Za-z0-9_]*)\)\s*:' 'COM host error mapper cases'

if ($comHostFilesScanned -eq 0) {
    Fail "COM host failure types" "no .cs files found under $($comHostSourceDirs -join ', ') - the layout changed and this check no longer proves anything."
} elseif ($thrownTypes.Count -eq 0) {
    Fail "COM host failure types" "found no 'throw new' anywhere in $comHostFilesScanned COM-host source files, which cannot be right - the pattern stopped matching and this check has switched itself off."
} elseif ($mapperCases) {
    $unmapped = @($thrownTypes | Where-Object { $mapperCases -cnotcontains $_ } | Sort-Object)
    if ($unmapped.Count -gt 0) {
        Fail "COM host failure types" "the COM host raises $($unmapped -join ', ') but ComHostErrorMapper has no case for $(if ($unmapped.Count -eq 1) { 'it' } else { 'them' }). Raised in the child, $(if ($unmapped.Count -eq 1) { 'it arrives' } else { 'they arrive' }) as ComHostRemoteException instead, so the tool layer cannot choose advice by type and ComGateway cannot recognise a disconnect - the message survives, the meaning does not. Add the case to ComHostErrorMapper.ToException, or raise a type it already models."
    } else {
        Pass "COM host failure types" "$($thrownTypes.Count) raised, all modelled ($comHostFilesScanned files scanned)"
    }
}

# ---------------------------------------------------------------------------------------------
# 11. Live-tier capability vocabulary.
#     T1/LiveTierInventoryTests holds the one vocabulary a live test may use to say what it needs of a
#     machine (its Requires trait), and Docs/live-tier-on-the-vm.md is where a person reads it: to build a
#     machine, and to write a filter. A capability missing there is a requirement nobody is told about.
# ---------------------------------------------------------------------------------------------
$script:Checks++
$inventorySource = Read-Type 'McpServer/OutlookAI.McpServer.Tests/T1/LiveTierInventoryTests.cs'
$runbook = Read-Source 'Docs/live-tier-on-the-vm.md'
if ($inventorySource -and $runbook) {
    # The whole vocabulary, not only the words no test guest has.
    $block = [regex]::Match($inventorySource,
        'string\[\]\s+AllCapabilities\s*=\s*\{(?<body>[^}]*)\}')
    if (-not $block.Success) {
        Fail "live-tier capability vocabulary" "could not find AllCapabilities in LiveTierInventoryTests.cs - the file changed shape and this check no longer proves anything."
    } else {
        # An entry is a quoted literal or the name of a `const string` in the same file. Both are resolved,
        # because a renamed constant would otherwise drop out of the checked set unseen. Comments go
        # before the split: they hold commas of their own.
        $body = $block.Groups['body'].Value -replace '(?m)//[^\r\n]*', ''
        $capabilities = @(
            foreach ($entry in ($body -split ',')) {
                $entry = $entry.Trim()
                if (-not $entry) { continue }
                $literal = [regex]::Match($entry, '^"([A-Za-z]+)"$')
                if ($literal.Success) { $literal.Groups[1].Value; continue }
                if ($entry -notmatch '^[A-Za-z_]\w*$') { continue }
                $const = [regex]::Match($inventorySource, "const\s+string\s+$([regex]::Escape($entry))\s*=\s*""([A-Za-z]+)""")
                if ($const.Success) { $const.Groups[1].Value }
                else { "<unresolved:$entry>" }
            })
        $unresolved = @($capabilities | Where-Object { $_ -like '<unresolved:*' })
        if ($capabilities.Count -eq 0) {
            Fail "live-tier capability vocabulary" "AllCapabilities parsed as empty, which cannot be right - the pattern stopped matching and this check has switched itself off."
        } elseif ($unresolved.Count -gt 0) {
            Fail "live-tier capability vocabulary" "AllCapabilities names $($unresolved -join ', ') but no matching 'const string' exists in LiveTierInventoryTests.cs, so this check cannot tell what those capabilities are called and would pass over them in silence."
        } else {
            $undocumented = @($capabilities | Where-Object { $runbook -cnotmatch [regex]::Escape("``$_``") } | Sort-Object)
            if ($undocumented.Count -gt 0) {
                Fail "live-tier capability vocabulary" "LiveTierInventoryTests allows $($undocumented -join ', ') but Docs/live-tier-on-the-vm.md never mentions $(if ($undocumented.Count -eq 1) { 'it' } else { 'them' }). The runbook is what somebody reads to decide whether a live test can move to a test machine, and what they build that machine from; a capability missing from it is a requirement nobody is told about."
            } else {
                Pass "live-tier capability vocabulary" "$($capabilities.Count) capabilities, all documented in the runbook"
            }
        }
    }
}

# ---------------------------------------------------------------------------------------------
# 11b. The live tier's Writes trait.
#     Writes=Nothing, declared per method, says that a live test changes nothing on its machine. The
#     read-only live runs select on it: on the Exchange VM while Office there can create no items, and
#     for every test that needs a delegate store. Its key and its one value live in T2/LiveRunFilters.cs,
#     which makes the run filters from them, and Docs/live-tier-on-the-vm.md says what it means. A filter
#     clause on a trait key no test carries is one VSTest does not evaluate at all, so a name that
#     changed on one side only would not show in a run.
# ---------------------------------------------------------------------------------------------
$script:Checks++
$filtersSource = Read-Type 'McpServer/OutlookAI.McpServer.Tests/T2/LiveRunFilters.cs'
if ($filtersSource -and $runbook) {
    $writesKey = [regex]::Match($filtersSource, 'const\s+string\s+WritesTrait\s*=\s*"([A-Za-z]+)"')
    $writesValue = [regex]::Match($filtersSource, 'const\s+string\s+WritesNothing\s*=\s*"([A-Za-z]+)"')
    if (-not $writesKey.Success -or -not $writesValue.Success) {
        Fail "live-tier Writes trait" "could not find WritesTrait and WritesNothing in T2/LiveRunFilters.cs - the file changed shape and this check no longer proves anything."
    } else {
        $writesToken = '`' + $writesKey.Groups[1].Value + '=' + $writesValue.Groups[1].Value + '`'
        if ($runbook -cnotmatch [regex]::Escape($writesToken)) {
            Fail "live-tier Writes trait" "T2/LiveRunFilters.cs declares the trait $writesToken but Docs/live-tier-on-the-vm.md never mentions it. It is what the maintainer's read-only workstation run selects on; a trait the runbook does not describe is a claim nobody reading it can check."
        } else {
            Pass "live-tier Writes trait" "$writesToken documented in the runbook"
        }
    }
}

# ---------------------------------------------------------------------------------------------
# 12. The Outlook Search value name stands in one place, and McpServer/README.md publishes it.
#     The add-in and the server both use AddInServerContract.DisableServerAssistedSearchValueName, so a
#     rename cannot leave one of them behind. Two mistakes no compiler sees:
#
#     (a) Somebody types "DisableServerAssistedSearch" again. When the two then differ, the add-in goes on
#         writing the value and the server reads a name nobody wrote: it reports uiSearchBackend as
#         "server-assisted" on a tuned machine for ever, and show_search_results warns an agent for
#         nothing that the user's Outlook search box looks somewhere else.
#     (b) The one copy is mistyped. It is Outlook's name, not OutlookAI's, and with a wrong one both halves
#         of the product still agree. The only other place that has it is McpServer/README.md, where a
#         user reads which value to set.
# ---------------------------------------------------------------------------------------------
$script:Checks++
$searchValueName = Get-Pinned 'McpServer/OutlookAI.Core/AddIn/AddInServerContract.cs' `
    'DisableServerAssistedSearchValueName\s*=\s*"([^"]+)"' 'Outlook Search value name (AddInServerContract.cs)'
if ($searchValueName) {
    # Every .cs file in the tree but build output and dot-directories, which hold git worktrees.
    $literal = '"' + $searchValueName + '"'
    $copies = @(
        Get-ChildItem -LiteralPath $RepoRoot -Filter '*.cs' -File -Recurse -ErrorAction SilentlyContinue |
            Where-Object {
                $rel = $_.FullName.Substring($RepoRoot.Length).TrimStart('\', '/')
                -not ($rel -split '[\\/]' | Where-Object { $_ -like '.*' -or $_ -eq 'bin' -or $_ -eq 'obj' })
            } |
            Where-Object { (Get-Content -LiteralPath $_.FullName -Raw) -cmatch [regex]::Escape($literal) } |
            ForEach-Object { $_.FullName.Substring($RepoRoot.Length).TrimStart('\', '/').Replace('\', '/') })

    if ($copies.Count -eq 0) {
        Fail "Outlook Search value name is defined once" "no .cs file contains the literal $literal, not even McpServer/OutlookAI.Core/AddIn/AddInServerContract.cs where it is declared - this check has stopped finding what it counts and proves nothing."
    } elseif ($copies.Count -gt 1 -or $copies[0] -ne 'McpServer/OutlookAI.Core/AddIn/AddInServerContract.cs') {
        Fail "Outlook Search value name is defined once" "$literal is written out in $($copies.Count) file$(if ($copies.Count -ne 1) { 's' }) - $($copies -join ', ') - but it may exist only in McpServer/OutlookAI.Core/AddIn/AddInServerContract.cs. Everything else reads AddInServerContract.DisableServerAssistedSearchValueName (the server re-exports it as HealthReporting.DisableServerAssistedSearchValueName). A second copy re-opens a mirror that fails silently: the add-in keeps writing the value, the server reads a name nobody wrote and reports uiSearchBackend as 'server-assisted' on a tuned machine for ever."
    } else {
        Pass "Outlook Search value name is defined once" "$searchValueName (McpServer/OutlookAI.Core/AddIn/AddInServerContract.cs)"
    }

    $serverReadme = Read-Source 'McpServer/README.md'
    if ($serverReadme) {
        $script:Checks++
        if ($serverReadme -cnotmatch [regex]::Escape($searchValueName)) {
            Fail "Outlook Search value name is documented" "AddInServerContract spells the Outlook Search value '$searchValueName' but McpServer/README.md never mentions it. That README is where the value the user may toggle is published, and it is the only copy outside the C# - a typo in the constant is agreed on by both halves of the product and disagrees with nothing except the documentation."
        } else {
            Pass "Outlook Search value name is documented" "$searchValueName (McpServer/README.md)"
        }
    }
}

# ---------------------------------------------------------------------------------------------
# 14. A build of the add-in outside Visual Studio does not register it.
#     The VSTO build targets write the registry of the PC that builds, on every build:
#     RegisterOfficeAddin runs SetOffice2007AddInRegistration, which points
#     HKCU\...\Outlook\Addins\OutlookAI - the key the installer writes - at the build output;
#     SetInclusionListEntry adds a VSTO trust entry for it; and Clean runs UnregisterOfficeAddin and
#     RemoveOfficeAddInSecurity. So without the guard in OutlookAI.csproj every plain msbuild of the
#     add-in, in any checkout, makes the Outlook of the person at that PC load whatever was just built
#     (AGENTS.md, "The add-in on the maintainer's workstation").
#
#     No compilation, test or build sees that guard, and deleting it breaks nothing at once. So its
#     shape is held here:
#       * each of the two writers has a stand-in: one UsingTask, conditioned exactly
#         '$(BuildingInsideVisualStudio)' != 'true', declared before the VSTO targets import (the
#         first UsingTask for a name wins), an inline RoslynCodeTaskFactory task that only logs its
#         NOT-REGISTERED-OUTSIDE-VS line - and without Override="true": Publish-AddInPayload.ps1 and
#         Switch-AddInBuild.ps1 bring Override stand-ins of their own, which win over these only
#         while these are not;
#       * RegisterFormRegions has no stand-in: a form region added later would be dropped from the
#         manifest of every command-line build, the release build's included;
#       * after the import, under the same condition, PrepareForRun and VSTOClean lose the targets
#         that call the writers, through $([MSBuild]::Unescape(...)) - a bare .Replace() returns the
#         list escaped, and MSBuild then looks for one target named after all of them (MSB4057).
# ---------------------------------------------------------------------------------------------
$script:Checks++
$q81 = 'the add-in build does not register itself outside Visual Studio (Q81)'
$projText = Read-Source 'OutlookAI.csproj'
if ($null -ne $projText) {
    $q81Problems = @()
    $outsideVs = "'`$(BuildingInsideVisualStudio)' != 'true'"
    $proj = New-Object System.Xml.XmlDocument
    $parsed = $true
    try { $proj.LoadXml($projText) } catch { $parsed = $false; $q81Problems += "OutlookAI.csproj does not parse as XML ($($_.Exception.Message)), so nothing here can be checked." }
    if ($parsed) {
        $ns = New-Object System.Xml.XmlNamespaceManager($proj.NameTable)
        $ns.AddNamespace('m', 'http://schemas.microsoft.com/developer/msbuild/2003')
        $top = @($proj.DocumentElement.ChildNodes | Where-Object { $_.NodeType -eq [System.Xml.XmlNodeType]::Element })
        $vstoImport = @($top | Where-Object {
                $_.LocalName -eq 'Import' -and
                $_.GetAttribute('Project').EndsWith('\OfficeTools\Microsoft.VisualStudio.Tools.Office.targets', [System.StringComparison]::OrdinalIgnoreCase)
            })
        if ($vstoImport.Count -ne 1) {
            $q81Problems += "OutlookAI.csproj imports OfficeTools\Microsoft.VisualStudio.Tools.Office.targets $($vstoImport.Count) time(s), not once - the file changed shape and this check no longer proves anything."
        }
        else {
            $importAt = [array]::IndexOf($top, $vstoImport[0])
            foreach ($task in @('SetOffice2007AddInRegistration', 'SetInclusionListEntry')) {
                $standIns = @($top | Where-Object { $_.LocalName -eq 'UsingTask' -and $_.GetAttribute('TaskName') -ceq $task })
                if ($standIns.Count -ne 1) {
                    $q81Problems += "${task}: $($standIns.Count) UsingTask(s) for it, not one - its stand-in is what keeps a command-line build from writing the registry."
                    continue
                }
                $ut = $standIns[0]
                if ($ut.GetAttribute('Condition') -cne $outsideVs) { $q81Problems += "${task}: its Condition is `"$($ut.GetAttribute('Condition'))`", not `"$outsideVs`"." }
                if ($ut.HasAttribute('Override')) { $q81Problems += "${task}: it carries Override=`"$($ut.GetAttribute('Override'))`" - the testbed's and Switch-AddInBuild.ps1's Override stand-ins win over this one only while it has none." }
                if ([array]::IndexOf($top, $ut) -gt $importAt) { $q81Problems += "${task}: declared AFTER the VSTO targets import, so the real task is the first UsingTask for the name and the stand-in never runs." }
                if ($ut.GetAttribute('TaskFactory') -cne 'RoslynCodeTaskFactory') { $q81Problems += "${task}: TaskFactory `"$($ut.GetAttribute('TaskFactory'))`", not RoslynCodeTaskFactory - it is no longer the inline stand-in." }
                $code = $ut.SelectSingleNode('m:Task/m:Code', $ns)
                if ($null -eq $code) { $q81Problems += "${task}: no inline Code - it is no longer the stand-in." }
                else {
                    if (-not $code.InnerText.Contains('NOT-REGISTERED-OUTSIDE-VS')) { $q81Problems += "${task}: its code no longer logs NOT-REGISTERED-OUTSIDE-VS." }
                    foreach ($writer in @('Registry', 'File.', 'Process.')) {
                        if ($code.InnerText.Contains($writer)) { $q81Problems += "${task}: its code names '$writer' - the stand-in may only log." }
                    }
                }
            }
            if (@($top | Where-Object { $_.LocalName -eq 'UsingTask' -and $_.GetAttribute('TaskName') -ceq 'RegisterFormRegions' }).Count -gt 0) {
                $q81Problems += "RegisterFormRegions has a stand-in. It is left alone on purpose: the add-in has no form region, so the real task writes nothing, and a stand-in would silently drop any future one from the manifest of every command-line build, the release build's included."
            }
            $chains = [ordered]@{
                'PrepareForRunDependsOn' = "`$([MSBuild]::Unescape(`$(PrepareForRunDependsOn.Replace('RegisterOfficeAddin', ''))))"
                'VSTOCleanDependsOn'     = "`$([MSBuild]::Unescape(`$(VSTOCleanDependsOn.Replace('RemoveOfficeAddInSecurity', '').Replace('UnregisterOfficeAddin', ''))))"
            }
            $groupsAfter = @($top | Where-Object { $_.LocalName -eq 'PropertyGroup' -and $_.GetAttribute('Condition') -ceq $outsideVs -and [array]::IndexOf($top, $_) -gt $importAt })
            foreach ($property in $chains.Keys) {
                $found = @($groupsAfter | ForEach-Object { $_.SelectNodes("m:$property", $ns) } | Where-Object { $_.InnerText -ceq $chains[$property] })
                if ($found.Count -ne 1) {
                    $q81Problems += "${property}: $($found.Count) of <$property>$($chains[$property])</$property> in a PropertyGroup conditioned `"$outsideVs`" after the VSTO import, not one - without it the targets that call the registry writers are scheduled again outside Visual Studio."
                }
            }
        }
    }
    if ($q81Problems.Count -gt 0) {
        Fail $q81 "$($q81Problems -join ' | ') The guard is the only thing between a plain msbuild of the add-in and the maintainer's own Outlook loading that build; see the comment above its UsingTasks in OutlookAI.csproj."
    } else {
        Pass $q81 "two stand-ins ahead of the VSTO import, RegisterFormRegions untouched, both chains stripped after it"
    }
}

# ---------------------------------------------------------------------------------------------
# 15. The add-in reaches OutlookAI.Core through ONE namespace, and nothing in that namespace runs
#     Outlook's COM session, a COM apartment thread or the search index (Q164 (a), decided by the
#     maintainer 2026-11-18).
#     Since Q167 (a) the add-in references Core's net48 build (OutlookAI.csproj). Core also holds
#     what must never run inside Outlook's own process - the COM session that attaches to Outlook
#     and registers a message filter, the STA runner, the index search over OLE DB, the MAPI
#     probes - where a hang or a crash takes Outlook down with it. So the add-in may use one part of
#     Core, the namespace OutlookAI.Core.AddIn in McpServer/OutlookAI.Core/AddIn/, and that part
#     uses nothing else of Core. No compiler holds either half - the rest of Core is public, because
#     the server uses it - so the rule is text, as #12 and #14 are:
#       (a) every reference to OutlookAI.Core in what the add-in compiles (OutlookAI.csproj's Compile
#           items) names OutlookAI.Core.AddIn: a using directive, an alias, a qualified or global::
#           name, and a type or assembly name in a string, which is how reflection would get round
#           the rule. And no Core.X written relative to the add-in's own OutlookAI namespace;
#       (b) every file of Core - linked ones included - that declares the namespace lies in that
#           folder, and every file in the folder declares it or a namespace inside it; and no file
#           of Core declares OutlookAI.Core itself, whose types a file in the folder could name
#           without writing a namespace at all;
#       (c) the folder's files name no other namespace of Core, whole or relative to their own (Com.X,
#           Services.X), and none of the calls that attach to Outlook, start a COM apartment thread,
#           register a COM message filter, open a MAPI session or open the index.
#     Comments are taken out first: they are not code. Strings stay in for (a) and for (c)'s calls -
#     "Outlook.Application" and "Search.CollatorDSO" live in strings - and come out for the names
#     only code can carry, Core.X and (c)'s relative namespaces.
# ---------------------------------------------------------------------------------------------
$script:Checks++
$q164 = 'the add-in reaches OutlookAI.Core only through OutlookAI.Core.AddIn, which stays out of Outlook''s COM session, COM threads and the index (Q164)'
$facadeNamespace = 'OutlookAI.Core.AddIn'
$coreDirRel = 'McpServer/OutlookAI.Core'
$facadeDirRel = 'McpServer/OutlookAI.Core/AddIn'
# One regex over a C# text for its comments and its string and character literals; the leftmost match
# wins, so a // inside a string stays in the string. Two of .NET's own replacements, with no script
# code per match, which kept this check from taking minutes on a busy machine: every comment becomes a
# space, and every literal stays, followed by a space, or becomes "" ('' for a character). A space
# rather than nothing, so that two tokens a comment separated stay apart.
$csCommentsAndLiterals = New-Object System.Text.RegularExpressions.Regex('//[^\n]*|/\*[\s\S]*?\*/|(?<lit>(?<q>")"{2,}[\s\S]*?"{3,}|@\$?(?<q>")(?:[^"]|"")*"|\$@(?<q>")(?:[^"]|"")*"|\$?(?<q>")(?:[^"\\\n]|\\.)*"|(?<q>'')(?:[^''\\\n]|\\.)+'')')
function Get-CSharpCode([string] $Text, [switch] $KeepStrings) {
    if ($KeepStrings) { return $csCommentsAndLiterals.Replace($Text, '${lit} ') }
    return $csCommentsAndLiterals.Replace($Text, '${q}${q} ')
}
# Every match of a pattern as "file: what it found", the rest of its line included.
function Find-CodeMatches([string] $Code, [string] $Pattern, [string] $Rel, [switch] $IgnoreCase) {
    $options = [System.Text.RegularExpressions.RegexOptions]::None
    if ($IgnoreCase) { $options = [System.Text.RegularExpressions.RegexOptions]::IgnoreCase }
    $out = @()
    foreach ($m in [regex]::Matches($Code, $Pattern, $options)) {
        $end = $Code.IndexOf([char]10, $m.Index)
        if ($end -lt 0) { $end = $Code.Length }
        $snippet = $Code.Substring($m.Index, [Math]::Min($end - $m.Index, 60))
        $out += ('{0}: {1}' -f $Rel, ($snippet.Trim() -replace '\s+', ' '))
    }
    return $out
}
# The namespaces a text declares, block-scoped or file-scoped.
function Get-DeclaredNamespaces([string] $Text) {
    return @([regex]::Matches($Text, '(?m)^\s*namespace\s+([A-Za-z_][\w.]*)\s*[;{]') | ForEach-Object { $_.Groups[1].Value })
}
# OutlookAI.Core named anywhere, unless .AddIn follows it.
$namesCoreButNotFacade = '(?<![\w.])OutlookAI\s*\.\s*Core\b(?!\s*\.\s*AddIn\b)'
# Core.X written relative to an enclosing OutlookAI namespace.
$namesCoreRelatively = '(?<![\w.])Core\s*\.\s*(?!AddIn\b)[A-Za-z_]\w*'
# What a file in the facade must not call or name, and what each one does.
$inProcessForbidden = [ordered]@{
    'GetActiveObject'         = 'attaches to a running Outlook'
    'GetTypeFromProgID'       = 'creates or attaches to a COM server by name'
    'GetTypeFromCLSID'        = 'creates or attaches to a COM server by class id'
    'Outlook\.Application'    = 'names Outlook''s own COM class'
    'CoRegisterMessageFilter' = 'registers a COM message filter'
    'IMessageFilter'          = 'is a COM message filter'
    'ApartmentState'          = 'starts a COM apartment thread'
    'CoInitialize'            = 'joins a thread to a COM apartment'
    'OleDb'                   = 'is the search index''s OLE DB provider'
    'CollatorDSO'             = 'is the Windows Search provider'
    'SystemIndex'             = 'is the Windows Search catalog'
    'MAPIInitialize'          = 'starts Extended MAPI'
    'MAPILogon'               = 'opens a MAPI session'
    'OutlookComSession'       = 'is Core''s COM session'
    'ComStaRunner'            = 'is Core''s STA runner'
}
$q164Problems = @()
$addinProjText = Read-Source 'OutlookAI.csproj'
$coreProjText = Read-Source "$coreDirRel/OutlookAI.Core.csproj"
if ($null -ne $addinProjText -and $null -ne $coreProjText) {
    $addinProj = New-Object System.Xml.XmlDocument
    $addinProj.LoadXml($addinProjText)
    $msb = New-Object System.Xml.XmlNamespaceManager($addinProj.NameTable)
    $msb.AddNamespace('m', 'http://schemas.microsoft.com/developer/msbuild/2003')
    $addinFiles = @($addinProj.SelectNodes('//m:Compile', $msb) | ForEach-Object { $_.GetAttribute('Include').Replace('\', '/') })

    # Core's files: every .cs under its folder but its build output, and every file it links.
    # The full path, so that a relative -RepoRoot cuts the same relative names as the default.
    $rootLength = (Resolve-Path -LiteralPath $RepoRoot).ProviderPath.TrimEnd('\', '/').Length + 1
    $coreDir = Join-Path $RepoRoot $coreDirRel
    $coreFiles = @(Get-ChildItem -LiteralPath $coreDir -Filter '*.cs' -File -Recurse -ErrorAction SilentlyContinue |
            ForEach-Object { $_.FullName.Substring($rootLength).Replace('\', '/') } |
            Where-Object { -not (($_.Substring($coreDirRel.Length + 1) -split '/') | Where-Object { $_ -eq 'bin' -or $_ -eq 'obj' }) })
    $coreProj = New-Object System.Xml.XmlDocument
    $coreProj.LoadXml($coreProjText)
    foreach ($c in @($coreProj.SelectNodes('//Compile[@Include]'))) {
        $linked = [System.IO.Path]::GetFullPath((Join-Path $coreDir $c.GetAttribute('Include')))
        $coreFiles += $linked.Substring($rootLength).Replace('\', '/')
    }

    # The scans must have found what they read, or this check proves nothing.
    foreach ($known in @('ThisAddIn.cs', 'TaskPane/AITaskPane.cs')) {
        if ($addinFiles -notcontains $known) { $q164Problems += "OutlookAI.csproj compiles no $known - the add-in's file list changed shape and part (a) no longer proves anything." }
    }
    if (@($coreFiles -like "$coreDirRel/Com/OutlookComSession*.cs").Count -eq 0) { $q164Problems += "no OutlookComSession in $coreDirRel/Com/ among Core's files - the scan of Core changed shape and parts (b) and (c) no longer prove anything." }

    # (a) The add-in's own sources.
    foreach ($rel in $addinFiles) {
        $text = Read-Source $rel
        if ($null -eq $text) { continue }
        $hits = @(Find-CodeMatches -Code (Get-CSharpCode $text -KeepStrings) -Pattern $namesCoreButNotFacade -Rel $rel) +
            @(Find-CodeMatches -Code (Get-CSharpCode $text) -Pattern $namesCoreRelatively -Rel $rel)
        foreach ($h in $hits) { if ($h) { $q164Problems += "(a) the add-in names Core outside $facadeNamespace - $h" } }
    }

    # (b) Where the namespace is declared, and that the root namespace is not.
    $siblings = @()
    $facadeFiles = @()
    foreach ($rel in $coreFiles) {
        $text = Read-Source $rel
        if ($null -eq $text) { continue }
        $inFacadeDir = $rel.StartsWith($facadeDirRel + '/', [System.StringComparison]::OrdinalIgnoreCase)
        if ($inFacadeDir) { $facadeFiles += $rel }
        # Read from the raw text, which is cheap; a file in the folder, and any other whose declarations
        # would break the rule, is read again without its comments and literals, so a namespace in a
        # comment is not a declaration.
        $declared = @(Get-DeclaredNamespaces $text)
        $suspect = @($declared | Where-Object { $_ -ceq 'OutlookAI.Core' -or $_ -ceq $facadeNamespace -or $_.StartsWith($facadeNamespace + '.', [System.StringComparison]::Ordinal) })
        if ($inFacadeDir -or $suspect.Count -gt 0) { $declared = @(Get-DeclaredNamespaces (Get-CSharpCode $text)) }
        foreach ($n in $declared) {
            $inFacade = ($n -ceq $facadeNamespace -or $n.StartsWith($facadeNamespace + '.', [System.StringComparison]::Ordinal))
            if ($inFacade -and -not $inFacadeDir) { $q164Problems += "(b) $rel declares $n outside $facadeDirRel/ - the add-in could use it, and part (c) would never read it." }
            if ($inFacadeDir -and -not $inFacade) { $q164Problems += "(b) $rel lies in $facadeDirRel/ but declares $n, not $facadeNamespace." }
            if ($n -ceq 'OutlookAI.Core') { $q164Problems += "(b) $rel declares the root namespace OutlookAI.Core, whose types a file in $facadeDirRel/ could use by name alone." }
            if (-not $inFacade -and $n.StartsWith('OutlookAI.Core.', [System.StringComparison]::Ordinal)) { $siblings += $n.Split('.')[2] }
        }
        if ($inFacadeDir -and $declared.Count -eq 0) { $q164Problems += "(b) $rel lies in $facadeDirRel/ but declares no namespace." }
    }
    $siblings = @($siblings | Sort-Object -Unique)
    foreach ($known in @('Com', 'IndexSearch')) {
        if ($siblings -notcontains $known) { $q164Problems += "no file of Core declares OutlookAI.Core.$known - the namespace scan changed shape and part (c) no longer proves anything." }
    }

    # (c) What the facade's files may not name or call.
    $namesSiblingRelatively = '(?<![\w.])(?:' + (($siblings | ForEach-Object { [regex]::Escape($_) }) -join '|') + ')\s*\.\s*[A-Za-z_]\w*'
    foreach ($rel in $facadeFiles) {
        $text = Read-Source $rel
        if ($null -eq $text) { continue }
        $withStrings = Get-CSharpCode $text -KeepStrings
        $codeOnly = Get-CSharpCode $text
        $hits = @(Find-CodeMatches -Code $withStrings -Pattern $namesCoreButNotFacade -Rel $rel) +
            @(Find-CodeMatches -Code $codeOnly -Pattern $namesCoreRelatively -Rel $rel) +
            @(Find-CodeMatches -Code $codeOnly -Pattern $namesSiblingRelatively -Rel $rel)
        foreach ($h in $hits) { if ($h) { $q164Problems += "(c) the facade names Core outside itself - $h" } }
        foreach ($token in $inProcessForbidden.Keys) {
            foreach ($h in @(Find-CodeMatches -Code $withStrings -Pattern ('\b' + $token) -Rel $rel -IgnoreCase)) {
                if ($h) { $q164Problems += "(c) $h $($inProcessForbidden[$token]), which must never run inside Outlook's process" }
            }
        }
    }

    if ($q164Problems.Count -gt 0) {
        Fail $q164 "$(@($q164Problems | Sort-Object -Unique) -join ' | ') The add-in runs inside Outlook's process, where a hang or a crash in Core's COM, MAPI or index code takes Outlook down; see the comment above Core's ProjectReference in OutlookAI.csproj."
    } elseif ($facadeFiles.Count -eq 0) {
        Pass $q164 "the add-in's $($addinFiles.Count) files name no part of Core, and $facadeDirRel/ holds no file yet"
    } else {
        Pass $q164 "the add-in's $($addinFiles.Count) files name Core only as $facadeNamespace; its $($facadeFiles.Count) file(s) name no other part of Core ($($siblings -join ', ')) and call nothing that attaches to Outlook, starts a COM thread or opens the index"
    }
}

# ---------------------------------------------------------------------------------------------
# 16. The scripts that look at windows compile Core's window calls, and every route to a guest carries
#     them.
#     McpServer/OutlookAI.Core/AddIn/NativeWindows.cs declares EnumWindows, GetWindowThreadProcessId,
#     IsWindowVisible, GetClassNameW and the rest once; a script compiles it after its own C# in one
#     Add-Type, reading it with ScriptHelpers.ps1's Get-NativeWindowsSource - beside the script on a
#     guest, where Core keeps it in a checkout. So:
#       (a) NativeWindows.cs has no using directive outside its namespace, which would have to come
#           first in a script's one compilation, and no $ or backtick, which a script that sends it
#           as text would have to escape;
#       (b) no script under Testbed/ declares EnumWindows itself in its C#;
#       (c) every route that brings the guest scripts to a guest brings NativeWindows.cs with them: the
#           scripts and the document $routes lists. A guest script that compiles it and travels alone
#           says on its travels-alone line that NativeWindows.cs is staged beside it.
# ---------------------------------------------------------------------------------------------
$script:Checks++
$q171p10 = 'the scripts that look at windows compile Core''s NativeWindows.cs, and every route to a guest stages it (Q171 (c))'
$p10Problems = @()
$nativeWindowsRel = 'McpServer/OutlookAI.Core/AddIn/NativeWindows.cs'
$nativeWindowsText = Read-Source $nativeWindowsRel
if ($null -eq $nativeWindowsText) {
    $p10Problems += "$nativeWindowsRel is missing - the scripts that look at windows compile it."
}
else {
    $nativeCode = Get-CSharpCode $nativeWindowsText
    $firstNamespace = $nativeCode.IndexOf('namespace ')
    if ($firstNamespace -lt 0 -or [regex]::IsMatch($nativeCode.Substring(0, $firstNamespace), '(?m)^\s*using\s')) {
        $p10Problems += "(a) $nativeWindowsRel has a using directive outside its namespace: in a script's one compilation after the script's own source, it would not be first."
    }
    if ($nativeWindowsText.IndexOf('$') -ge 0 -or $nativeWindowsText.IndexOf('`') -ge 0) {
        $p10Problems += "(a) $nativeWindowsRel holds a `$ or a backtick, which a script that sends it as text would have to escape."
    }
}
$compilers = @()
foreach ($file in @(Get-ChildItem -LiteralPath (Join-Path $RepoRoot 'Testbed') -Filter '*.ps1' -File -Recurse -ErrorAction SilentlyContinue)) {
    $rel = $file.FullName.Substring((Resolve-Path -LiteralPath $RepoRoot).ProviderPath.TrimEnd('\', '/').Length + 1).Replace('\', '/')
    $text = [System.IO.File]::ReadAllText($file.FullName)
    if ([regex]::IsMatch($text, 'extern\s+bool\s+EnumWindows\s*\(')) {
        $p10Problems += "(b) $rel declares EnumWindows in its own C#: compile Core's NativeWindows.cs after it instead (Get-NativeWindowsSource)."
    }
    if ($rel -ne 'Testbed/guest/ScriptHelpers.ps1' -and [regex]::IsMatch($text, '\(Get-NativeWindowsSource\)')) {
        $compilers += $rel
        $travelsAlone = [regex]::Match($text, '(?m)^\s*#\s*travels-alone:.*$')
        if ($rel.StartsWith('Testbed/guest/') -and $travelsAlone.Success -and $travelsAlone.Value.IndexOf('NativeWindows.cs') -lt 0) {
            $p10Problems += "(c) $rel compiles NativeWindows.cs and travels alone, but its travels-alone line does not say NativeWindows.cs is staged beside it."
        }
    }
}
$routes = [ordered]@{
    'Testbed/host/Invoke-LiveTierOnGuest.ps1'   = "'McpServer\OutlookAI.Core\AddIn\NativeWindows.cs'"
    'Testbed/host/Invoke-TrustRemovalProbe.ps1' = "'McpServer\OutlookAI.Core\AddIn\NativeWindows.cs'"
    'Testbed/host/Invoke-ReleaseRehearsal.ps1'  = "'McpServer\OutlookAI.Core\AddIn\NativeWindows.cs'"
    'Testbed/README.md'                         = '`McpServer/OutlookAI.Core/AddIn/NativeWindows.cs`'
}
foreach ($route in $routes.Keys) {
    $text = Read-Source $route
    if ($null -eq $text) { $p10Problems += "(c) $route is missing - it is one of the routes that stage the guest scripts."; continue }
    if ($text.IndexOf($routes[$route]) -lt 0) {
        $p10Problems += "(c) $route stages the guest scripts without NativeWindows.cs ($($routes[$route])), which the scripts that look at windows compile beside themselves."
    }
}
if ($compilers.Count -lt 5) {
    $p10Problems += "only $($compilers.Count) script(s) compile NativeWindows.cs ($($compilers -join ', ')), where five did on 2026-11-20 - the scan changed shape, or a script went back to declaring its own window calls."
}
if ($p10Problems.Count -gt 0) {
    Fail $q171p10 "$($p10Problems -join ' | ')"
} else {
    Pass $q171p10 "$($compilers.Count) scripts compile it ($($compilers -join ', ')); no script declares EnumWindows itself; $($routes.Count) staging routes carry it"
}

# ---------------------------------------------------------------------------------------------
# 17. The developer version is one value wherever it is written.
#     Every build that is not a release carries 99.99.99.0: the add-in through
#     Properties/AssemblyInfo.cs, the mail server and its tools through McpServer/Directory.Build.props.
#     Tools/Switch-AddInBuild.ps1 stamps it into a dev build's manifests; Testbed/host/Publish-AddInPayload.ps1
#     builds at it by default and refuses it for a release. And the add-in's updater reads a major of 99
#     as a developer build, which it never updates (UpdateService.RunCheckAsync). If one of them moves
#     alone, a developer build replaces itself with the latest release, or the payload builder lets a
#     release through that carries the developer version.
# ---------------------------------------------------------------------------------------------
$script:Checks++
$devVersionWhat = 'the developer version is one value wherever it is written (the survey''s X04)'
$devVersionSites = [ordered]@{
    'Properties/AssemblyInfo.cs AssemblyVersion'                = @('Properties/AssemblyInfo.cs', '\[assembly:\s*AssemblyVersion\("([^"]+)"\)\]')
    'Properties/AssemblyInfo.cs AssemblyFileVersion'            = @('Properties/AssemblyInfo.cs', '\[assembly:\s*AssemblyFileVersion\("([^"]+)"\)\]')
    'McpServer/Directory.Build.props Version'                   = @('McpServer/Directory.Build.props', '<Version>([^<]+)</Version>')
    'Tools/Switch-AddInBuild.ps1 $DevVersion'                   = @('Tools/Switch-AddInBuild.ps1', '(?m)^\$DevVersion\s*=\s*''([^'']+)''')
    'Testbed/host/Publish-AddInPayload.ps1 $DeveloperVersion'   = @('Testbed/host/Publish-AddInPayload.ps1', '(?m)^\$DeveloperVersion\s*=\s*''([^'']+)''')
    'Testbed/host/Publish-AddInPayload.ps1 -Version''s default' = @('Testbed/host/Publish-AddInPayload.ps1', '\[string\]\s*\$Version\s*=\s*''([^'']+)''')
}
$devVersions = [ordered]@{}
foreach ($site in $devVersionSites.Keys) {
    $found = Get-Pinned $devVersionSites[$site][0] $devVersionSites[$site][1] "developer version ($site)"
    if ($found) { $devVersions[$site] = $found }
}
$updaterMajor = Get-Pinned 'Services/UpdateService.cs' 'GetName\(\)\.Version\.Major\s*==\s*(\d+)' 'developer version (UpdateService.cs, the updater''s test for a developer build)'
if ($devVersions.Count -eq $devVersionSites.Count -and $updaterMajor) {
    $distinct = @($devVersions.Values | Sort-Object -Unique)
    $shape = [regex]::Match([string]$distinct[0], '^(\d+)\.\d+\.\d+\.\d+$')
    $devProblems = @()
    if ($distinct.Count -ne 1) {
        $devProblems += "the six places hold $($distinct.Count) values: " + (@($devVersions.Keys | ForEach-Object { "$_ = $($devVersions[$_])" }) -join '; ')
    }
    elseif (-not $shape.Success) {
        $devProblems += "'$($distinct[0])' is not a four-part version, which every one of the six places needs"
    }
    elseif ([int]$shape.Groups[1].Value -ne [int]$updaterMajor) {
        $devProblems += "the developer version is $($distinct[0]), but the add-in's updater takes a major of $updaterMajor for a developer build (Services/UpdateService.cs), so it would update a developer build to the latest release"
    }
    if ($devProblems.Count -gt 0) {
        Fail $devVersionWhat "$($devProblems -join ' | '). Change the developer version in all six places and the updater's major with them."
    } else {
        Pass $devVersionWhat "$($distinct[0]) in all $($devVersions.Count) places, and the updater's developer major $updaterMajor"
    }
}

Write-Host ""
if ($script:Failures.Count -gt 0) {
    foreach ($f in $script:Failures) {
        Write-Host "::error::PINNED CONSTANT DRIFT - $f"
    }
    Write-Error "$($script:Failures.Count) of $($script:Checks) cross-file invariants failed. See Docs/magic-numbers.md for what each one protects."
    exit 1
}

Write-Host "All $($script:Checks) cross-file invariants hold."
exit 0
