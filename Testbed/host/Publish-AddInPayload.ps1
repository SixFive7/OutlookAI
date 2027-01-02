# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    Builds the OutlookAI add-in on the host from a named commit, packages it with the product's own
    installer, and stages it for a test guest - without registering, trusting or loading anything on
    the host.

.DESCRIPTION
    Some live tests read what only the add-in writes, the first time it runs inside Outlook (they
    declare Requires=AddInRegistry), and fail on a guest without it. This is the host half of putting it
    there; the guest half is Testbed/guest/Install-OutlookAIAddIn.ps1.

    It builds a commit, a `git archive` of it and never the working tree, and does not take a released
    installer. The add-in and the mail server agree about those registry values through one file,
    McpServer/OutlookAI.Core.AddIn/AddInServerContract.cs, and the suite on the guest is built from a commit by
    Testbed/host/Publish-LiveTierPayload.ps1. A released add-in beside that suite would leave a change to
    the contract untested, or let it pass for the wrong reason. The manifest this script writes records
    the commit, and the guest script compares it with the suite's.

    What it makes, in -OutDir:

      AddIn.zip -> C:\OutlookAI-Q5\addin\   the add-in's installer (Installer.iss, compiled here) and
                                            addin-payload.json, the manifest that pins every hash the
                                            guest checks.

    What it needs and only checks:

      vstor_redist.exe -> C:\OutlookAI-Q5\media\   the VSTO runtime redistributable, held to its pinned
                                                   SHA-256 and length (Testbed/MEDIA.md). The installer
                                                   carries it, but a silent install skips it, so the
                                                   guest script installs it from this copy.

    A plain build of the add-in registers it on the PC that builds it. The VSTO build targets
    (Microsoft.VisualStudio.Tools.Office.targets, under Visual Studio's MSBuild folder) run, as part of
    an ordinary Build:

      RegisterOfficeAddin     -> SetOffice2007AddInRegistration writes
                                 HKCU\Software\Microsoft\Office\Outlook\Addins\OutlookAI with
                                 Manifest = <this build's output>\OutlookAI.vsto|vstolocal. The
                                 installer writes the same key, so the build silently points the PC's
                                 own Outlook at the build output, from its next start.
      SetInclusionListEntry   -> a VSTO trust entry for the build output, under
                                 HKCU\Software\Microsoft\VSTO\Security\Inclusion.
      RegisterFormRegions     -> Outlook form-region registrations. This add-in has none, so it writes
                                 nothing today.

    The add-in must never be installed, registered or run on the host. Three independent guards see to
    that, and the third is the one that counts:

      1. RegisterOfficeAddin is not scheduled. PrepareForRunDependsOn is passed as a global property,
         which a project file cannot override, set to the chain the VSTO targets would have built
         without the registration target.
      2. The three writing tasks are replaced. A generated targets file, imported through MSBuild's
         CustomBeforeMicrosoftCommonTargets hook, declares them as inline tasks with Override="true"
         that only log a TESTBED-NO-HOST-WRITE line naming what they did not write. The build log is
         checked for those lines afterwards: a stand-in that never ran is a real task that did.
      3. The host is compared before and after, and the script fails on any trace: the keys those tasks
         write, the add-in's own key and six CurrentUser certificate stores. A value that names this
         build's directory, its signing key or that key's thumbprint is a failure. So is any change to
         the OutlookAI add-in registration, which is put back before the script stops.

    The VSTO targets themselves run unmodified. The manifests they make do not depend on the three tasks,
    as long as the add-in has no form region; the script refuses a commit that declares one.

    Signing: VSTO needs signed manifests. A testbed build signs with a throwaway self-signed certificate
    made for this one build in Cert:\CurrentUser\My, and deletes it, private key included, before the
    script ends. The guest trusts that build's public key, which the manifest carries.

    Version: 99.99.99.0 by default, which is what every developer build carries and is higher than any
    release, so the add-in's own updater never replaces the build under test. The commit is what
    identifies the build; the manifest records it.

    The installer leaves out the MCP server and the helper that sets up its .NET runtime. The live tier
    builds and starts a server of its own from the suite's source, and the add-in needs one only to
    register it with AI apps, which a guest does not have. A test of the installed product builds with
    -WithServer, and then the installer carries both, and RegisterAI, as a release's does.

    The add-in references McpServer/OutlookAI.Core.AddIn, so the build restores that project's packages first
    and the add-in's folder gets OutlookAI.Core.AddIn.dll as well. The restore writes inside the build tree and
    in NuGet's own caches under the user profile.

    The release build (-ReleaseSigningThumbprint) is for Tools/Publish-Release.ps1, which builds every
    release through this script, so that the three guards hold there too. It differs in this:
      * the manifests are signed with that certificate, which is already in Cert:\CurrentUser\My with its
        private key, and no certificate is made or deleted. Guard 3 then counts the key's thumbprint and
        public key as a trace only on lines the build added, because the key belongs on the host. The
        build directory counts wherever it appears;
      * Properties/AssemblyInfo.cs is stamped with -Version, and the OutlookAI.dll and OutlookAI.Core.AddIn.dll
        that Outlook loads must carry it, so one release has one version;
      * the MCP server is published into publish\McpServer, framework-dependent, and both of its
        executables must carry the version;
      * the runtime helper, OutlookAI.RuntimeSetup, is published into publish\RuntimeSetup for .NET
        Framework 4.8, because it runs before any .NET 11 is on the PC, and must carry the version;
      * RegisterAI, which that helper, the add-in and OutlookAI Settings run to keep the server registered
        in the AI apps on the PC, is copied into publish\RegisterAI, held to its pinned hash and length;
      * it stops at the unsigned installer: no guest manifest and no AddIn.zip. Signing the installer and
        publishing it are Tools/Publish-Release.ps1's.

    -CompareInstalledTargets only compares guard 2's stand-ins with the VSTO targets of every Visual
    Studio on this PC that has the Office workload. An update of Visual Studio can change those targets,
    and a stand-in that misses a parameter or a writer lets a build register the add-in again, without a
    word. Tools/Publish-Release.ps1 runs this before every release and refuses one unless it passes. It
    fails on a PC with no such Visual Studio, where the self-test only skips the comparison.

    It takes no -VMName, because it only builds on the host. The next command,
    Testbed/host/Copy-ToGuest.ps1, names the guest.

    Runs under Windows PowerShell 5.1 and PowerShell 7. It needs Visual Studio with the Office workload
    and Inno Setup 6; a release and -WithServer also need the .NET 11 SDK and the staged RegisterAI.

.PARAMETER RepoRoot
    Repository root. Defaults to two levels above this script.

.PARAMETER OutDir
    Where everything lands. Default: .work/testbed-addin-payload under the repository root, which git
    ignores. Refused inside a git working tree anywhere but under .work/, and refused when the full path
    contains ',' or ';', which MSBuild's command line splits on.

.PARAMETER Ref
    The commit to build. HEAD by default. Uncommitted changes are not in the build.

.PARAMETER VstoRuntimePath
    The staged VSTO runtime redistributable. Default: .work/media/vstor_redist.exe. Held to its pinned
    hash and copied into the build tree for the installer, never downloaded.

.PARAMETER RegisterAiPath
    The staged RegisterAI.exe. Default: .work/media/RegisterAI.exe. Held to its pinned hash and length and
    copied into the build tree, never downloaded. Only a release and -WithServer need it.

.PARAMETER MSBuildPath
    MSBuild.exe to use. Default: found with vswhere, from a Visual Studio that has the Office
    workload - the only kind that carries the VSTO build targets.

.PARAMETER IsccPath
    Inno Setup's ISCC.exe. Default: PATH, then the per-user and per-machine Inno Setup 6 folders.

.PARAMETER Version
    Four-part version for the ClickOnce manifests and the installer, and for the server when the
    installer carries it. Default: 99.99.99.0.

.PARAMETER BuildTimeoutMinutes
    How long the add-in's build, and each publish of the server and its helper, may take before it is
    stopped. Default: 20.

.PARAMETER SelfTest
    Run the pure decisions against made-up inputs and exit. Builds nothing and reads no registry and no
    certificate. Runs on the build VM with every other -SelfTest.

.PARAMETER ReleaseSigningThumbprint
    For Tools/Publish-Release.ps1: build the release, signed with this certificate from
    Cert:\CurrentUser\My, and stop at the unsigned installer. -Version must then be the release's own,
    never 99.99.99.0.

.PARAMETER WithServer
    A testbed build whose installer carries the MCP server, its runtime helper and RegisterAI, as a
    release's does. For a test of the installed product on a guest. The rest is as without it: the
    throwaway certificate, the guest manifest and AddIn.zip.

.PARAMETER CompareInstalledTargets
    Compare guard 2's stand-ins with the installed VSTO targets and exit: 0 when every Visual Studio with
    the Office workload here passes, 1 when one does not or when there is none. Reads one XML file per
    Visual Studio and writes nothing.

.EXAMPLE
    pwsh -File Testbed/host/Publish-AddInPayload.ps1 -CompareInstalledTargets
    pwsh -File Testbed/host/Publish-AddInPayload.ps1
    pwsh -File Testbed/host/Publish-AddInPayload.ps1 -Ref 1a2b3c4 -VstoRuntimePath D:\media\vstor_redist.exe
#>
[CmdletBinding()]
param(
    [string] $RepoRoot,
    [string] $OutDir,
    [string] $Ref = 'HEAD',
    [string] $VstoRuntimePath,
    [string] $RegisterAiPath,
    [string] $MSBuildPath,
    [string] $IsccPath,
    [string] $Version = '99.99.99.0',
    [int]    $BuildTimeoutMinutes = 20,
    [string] $ReleaseSigningThumbprint,
    [switch] $WithServer,
    [switch] $CompareInstalledTargets,
    [switch] $SelfTest
)

$ErrorActionPreference = 'Stop'
if (Test-Path Variable:\PSNativeCommandUseErrorActionPreference) {
    $PSNativeCommandUseErrorActionPreference = $false
}

# The running edition's own Security and Utility modules, by path: Windows PowerShell 5.1 started from
# PowerShell 7 finds 7's copies and can use neither, and this script needs Get-FileHash, the Cert: drive
# and Get-AuthenticodeSignature. That file's header has the whole of it.
. (Join-Path $PSScriptRoot 'OwnEditionModules.ps1')

# Set here and not in param(): Windows PowerShell 5.1 leaves $PSScriptRoot empty while it evaluates
# param() defaults under -File, and the script would throw before it starts.
if (-not $RepoRoot) { $RepoRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot) }

# ---------------------------------------------------------------------------------------------
# Everything this script names, in one place.
# ---------------------------------------------------------------------------------------------

# The pins of both install files are in Testbed/media/media.json. No build downloads either:
# Testbed/host/Get-TestbedMedia.ps1 does, and this script holds what is there to its pin.
. (Join-Path $PSScriptRoot 'TestbedMedia.ps1')

# The VSTO runtime redistributable, which every installer carries.
$vstoRuntimeItem   = Get-TestbedMediaItem 'vsto-runtime'
$VstoRuntimeSha256 = $vstoRuntimeItem.sha256.ToUpperInvariant()
$VstoRuntimeBytes  = $vstoRuntimeItem.bytes
$VstoRuntimeSource = $vstoRuntimeItem.url

# RegisterAI, which setup's helper, the add-in and OutlookAI Settings run to keep the mail server
# registered in the AI apps on the PC.
$registerAiItem    = Get-TestbedMediaItem 'registerai'
$RegisterAiVersion = $registerAiItem.version
$RegisterAiSha256  = $registerAiItem.sha256.ToUpperInvariant()
$RegisterAiBytes   = $registerAiItem.bytes
$RegisterAiSource  = $registerAiItem.url
# Where the installer carries it: publish\RegisterAI lands at {app}\RegisterAI, where OutlookAI.Core's
# RegisterAiTool.Under looks for it. T1 InstallerClientRegistrationTests holds the two together.
$RegisterAiPublishFolder = 'RegisterAI'
$RegisterAiFileName = 'RegisterAI.exe'

$StandInSentinel = 'TESTBED-NO-HOST-WRITE'
# The throwaway signing certificate's subject. The cleanup after the build looks in every store for a
# certificate with this subject and the build's thumbprint.
$ThrowawaySubject = 'CN=OutlookAI Testbed'

# What every developer build carries (Properties/AssemblyInfo.cs, McpServer/Directory.Build.props), so
# a release build may not carry it.
$DeveloperVersion = '99.99.99.0'

# The two executables the MCP server's publish must produce, each stamped with this build's version.
$ServerExecutables = @('OutlookAI.McpServer.exe', 'OutlookAI.ComHost.exe')
# The helper Installer.iss runs from {app}\RuntimeSetup to set up the server's .NET runtime.
$RuntimeSetupExecutable = 'OutlookAI.RuntimeSetup.exe'
# Where in OutlookAI's folder the packages' own notice files go.
$PackageNoticesFolder = 'package-notices'

# The one registry key whose change is always a failure and never a warning: Outlook loads an add-in
# by it.
$AddinRegistrationKey = 'Software\Microsoft\Office\Outlook\Addins\OutlookAI'

# The files through which the add-in and the mail server agree: both are in OutlookAI.Core.AddIn, which both
# programs use. The manifest carries their hashes;
# Testbed/guest/Install-OutlookAIAddIn.ps1 holds the same list.
$ContractFiles = @('McpServer/OutlookAI.Core.AddIn/AddInServerContract.cs', 'McpServer/OutlookAI.Core.AddIn/OfficeSettingKeys.cs')

# Where the guest script expects the files; the instructions this prints name them.
$GuestAddInRoot = 'C:\OutlookAI-Q5\addin'
$GuestMediaRoot = 'C:\OutlookAI-Q5\media'
$ManifestFileName = 'addin-payload.json'

# The helpers the scripts share: Say, the self-test's assertions, and Invoke-NativeCommand, through which
# every program is called, so that Windows PowerShell 5.1 does not end the script on a program's first
# line on stderr.
. (Join-Path $PSScriptRoot '..\guest\ScriptHelpers.ps1')
# The add-in build's three guards, their helpers and the values they rest on. Tools/Switch-AddInBuild.ps1,
# the other script that builds the add-in, uses them too.
. (Join-Path $PSScriptRoot 'AddInBuild.ps1')

# ---------------------------------------------------------------------------------------------
# Decisions. Everything up to the I/O section decides from its arguments, so -SelfTest can drive it on
# any machine; the few that read a package folder say so.
# ---------------------------------------------------------------------------------------------

function Test-IsTestbedGuestIdentity {
    param([string] $ComputerName, [string] $UserName)
    # This script builds on the host. A guest has the identity Testbed/host/New-AnswerFile.ps1 gives it:
    # an OAI-* machine, logged on as vmadmin.
    if ($ComputerName -and $ComputerName.StartsWith('OAI-', [System.StringComparison]::OrdinalIgnoreCase)) { return $true }
    if ($UserName -and $UserName -eq 'vmadmin') { return $true }
    return $false
}

# Guard 3. A snapshot is a sorted list of lines, compared as a set.
function Compare-HostSnapshot {
    param([string[]] $Before, [string[]] $After)
    $b = @{}
    foreach ($l in @($Before)) { if ($null -ne $l) { $b[$l] = $true } }
    $a = @{}
    foreach ($l in @($After)) { if ($null -ne $l) { $a[$l] = $true } }
    $added = @()
    foreach ($l in $a.Keys) { if (-not $b.ContainsKey($l)) { $added += $l } }
    $removed = @()
    foreach ($l in $b.Keys) { if (-not $a.ContainsKey($l)) { $removed += $l } }
    return [pscustomobject]@{
        Added   = @($added | Sort-Object)
        Removed = @($removed | Sort-Object)
        Same    = ($added.Count -eq 0 -and $removed.Count -eq 0)
    }
}

# Guard 3's verdict on traces. A throwaway key did not exist before the build, so any line that names it
# afterwards is a trace. The release key did, and belongs there afterwards too - in My, and in
# TrustedPublisher and CA where the installed release put its public half - so for it only lines the build
# added count. The build directory counts wherever it appears.
function Find-HostTraces {
    param([string[]] $Before, [string[]] $After, [string] $BuildDirectory, [string] $Thumbprint, [string] $ModulusBase64, [switch] $KeyExistedBefore)
    if (-not $KeyExistedBefore) {
        return @(Find-BuildFootprint -Lines $After -BuildDirectory $BuildDirectory -Thumbprint $Thumbprint -ModulusBase64 $ModulusBase64)
    }
    $added = @((Compare-HostSnapshot -Before $Before -After $After).Added)
    $hits = @(Find-BuildFootprint -Lines $After -BuildDirectory $BuildDirectory) +
        @(Find-BuildFootprint -Lines $added -Thumbprint $Thumbprint -ModulusBase64 $ModulusBase64)
    return @($hits | Where-Object { $null -ne $_ } | Sort-Object -Unique)
}

# Gives every AssemblyVersion and AssemblyFileVersion attribute the release version. A source with only
# one of them would ship a DLL whose two versions disagree, so a text that misses either returns $null.
function Set-AssemblyInfoVersion {
    param([string] $Text, [string] $Version)
    $assembly = [regex]'AssemblyVersion\("[^"]*"\)'
    $file = [regex]'AssemblyFileVersion\("[^"]*"\)'
    if ($assembly.Matches($Text).Count -eq 0 -or $file.Matches($Text).Count -eq 0) { return $null }
    $Text = $assembly.Replace($Text, ('AssemblyVersion("' + $Version + '")'))
    return $file.Replace($Text, ('AssemblyFileVersion("' + $Version + '")'))
}

# The MCP server's publish. Framework-dependent: self-contained would add about 70 MB and pass the
# updater's 50 MB download cap. -p:Version gives the server the add-in's version. No build servers, so
# nothing outlives the publish.
function Get-ServerPublishArgumentList {
    param([string] $ProjectPath, [string] $Version, [string] $OutputDir)
    $project = $ProjectPath
    if ($project -match '\s') { $project = '"' + $project + '"' }
    $output = $OutputDir
    if ($output -match '\s') { $output = '"' + $output + '"' }
    return @('publish', $project, '-c', 'Release', '-r', 'win-x64', '--self-contained', 'false',
        "-p:Version=$Version", '-o', $output, '--disable-build-servers', '--nologo')
}

# Every program file the installer carries that this repository does not build has its licence notice in
# THIRD-PARTY-NOTICES.txt, which names each one by its place in OutlookAI's folder, on a line of its own.
# A package that enters the payload without one stops the build here. A program file is a .dll or an .exe,
# or the add-in's deployment copy of one, which has .deploy added to its name and sits in a folder named
# after the version; the list calls that folder Application Files\OutlookAI_<version>\. OutlookAI's own
# files, OutlookAI*, are under LICENSE, and a file that is no program needs no entry.
function Test-ForeignProgramFile {
    param([string] $RelativePath)
    $leaf = Split-Path -Leaf $RelativePath
    return (($leaf -match '\.(dll|exe)(\.deploy)?$') -and ($leaf -notlike 'OutlookAI*'))
}

# A file's place in the form the list gives it: the deployment folder without its version.
function ConvertTo-NoticePlace {
    param([string] $RelativePath)
    return ($RelativePath -replace '^Application Files\\OutlookAI_[^\\]+\\', 'Application Files\OutlookAI_<version>\')
}

# The files the list does not name, each in the form the list would give it: the program files of
# other makers, and the packages' own notice files copied under package-notices\.
function Get-UnnoticedPayloadFiles {
    param([string[]] $RelativePaths, [string] $NoticesText)
    $missing = @()
    foreach ($relative in $RelativePaths) {
        $isPackageNotice = $relative.StartsWith($PackageNoticesFolder + '\', [System.StringComparison]::OrdinalIgnoreCase)
        if (-not $isPackageNotice -and -not (Test-ForeignProgramFile -RelativePath $relative)) { continue }
        $listed = ConvertTo-NoticePlace -RelativePath $relative
        if (-not [regex]::IsMatch($NoticesText, '(?mi)^  ' + [regex]::Escape($listed) + '\s')) { $missing += $listed }
    }
    return $missing
}

# Whether a tree's Installer.iss puts THIRD-PARTY-NOTICES.txt in OutlookAI's folder.
function Test-InstallerCarriesNotices {
    param([string] $InstallerText)
    return [regex]::IsMatch($InstallerText, '(?mi)^[ \t]*Source:[ \t]*"THIRD-PARTY-NOTICES\.txt"')
}

# A package's own notice of the other people's code it may hold - THIRD-PARTY-NOTICES.TXT in Microsoft's
# packages - which NuGet leaves in the package cache and no build copies into its output. Setup carries
# each one as the package ships it, under package-notices\. They are copied at build time and never
# committed: they hold other people's e-mail addresses, which this repository may not.
function Test-PackageNoticeFileName {
    param([string] $Name)
    return [bool]($Name -match '^third-?party-?notices(\.txt|\.md)?$')
}

# The packages a build's restore records - each obj\project.assets.json, parsed - say provide the given
# file names: for each name, in lower case, the runtime files of that name in any target, each with its
# package's key, id/version, and its path in the package. A name two packages provide gives both, so no
# notice is missed; a name none provides - the files from Visual Studio, OutlookAI's own - gives none.
function Get-ProvidedFiles {
    param([object[]] $AssetsRecords, [string[]] $FileNames)
    $found = @{}
    foreach ($n in $FileNames) { $found[$n.ToLowerInvariant()] = [ordered]@{} }
    foreach ($record in $AssetsRecords) {
        if ($null -eq $record -or $null -eq $record.targets) { continue }
        foreach ($target in $record.targets.PSObject.Properties) {
            foreach ($library in $target.Value.PSObject.Properties) {
                if ([string]$library.Value.type -ne 'package') { continue }
                foreach ($section in @('runtime', 'runtimeTargets')) {
                    $files = $library.Value.$section
                    if ($null -eq $files) { continue }
                    foreach ($file in $files.PSObject.Properties) {
                        $name = ($file.Name -split '/')[-1].ToLowerInvariant()
                        if ($found.ContainsKey($name)) { $found[$name]["$($library.Name)|$($file.Name)"] = [pscustomobject]@{ Key = $library.Name; Path = $file.Name } }
                    }
                }
            }
        }
    }
    return $found
}

# Those packages' keys, once each.
function Get-ProvidingPackages {
    param([object[]] $AssetsRecords, [string[]] $FileNames)
    $provided = Get-ProvidedFiles -AssetsRecords $AssetsRecords -FileNames $FileNames
    return @($provided.Values | ForEach-Object { $_.Values } | ForEach-Object { $_.Key } | Sort-Object -Unique)
}

# The folder a package was restored to, by the restore records and the package folders they name.
function Get-PackageFolder {
    param([object[]] $AssetsRecords, [string] $Key)
    foreach ($record in $AssetsRecords) {
        if ($null -eq $record.libraries -or $null -eq $record.packageFolders) { continue }
        $library = $record.libraries.PSObject.Properties[$Key]
        if ($null -eq $library) { continue }
        foreach ($root in $record.packageFolders.PSObject.Properties) {
            $candidate = Join-Path $root.Name ([string]$library.Value.path).Replace('/', '\')
            if (Test-Path -LiteralPath $candidate) { return $candidate }
        }
    }
    throw "No package folder the restore records name holds $Key."
}

# Where a file of the payload comes from, as THIRD-PARTY-NOTICES.txt names it in its second column: the
# package and version whose file it is, byte for byte. When no package's file of that name has its bytes, it
# is every package that provides the name, and with none 'Visual Studio', whose tools put the rest there.
# $Provided is Get-ProvidedFiles' for the payload's names. Reads the file and the package folders.
function Get-PayloadFileOrigins {
    param([object[]] $AssetsRecords, [hashtable] $Provided, [string] $Path)
    $name = ((Split-Path -Leaf $Path) -replace '\.deploy$', '').ToLowerInvariant()
    $candidates = @()
    if ($Provided.ContainsKey($name)) { $candidates = @($Provided[$name].Values) }
    if ($candidates.Count -eq 0) { return @('Visual Studio') }
    $hash = (Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash
    $same = @($candidates | Where-Object {
            $file = Join-Path (Get-PackageFolder -AssetsRecords $AssetsRecords -Key $_.Key) $_.Path.Replace('/', '\')
            (Test-Path -LiteralPath $file) -and (Get-FileHash -LiteralPath $file -Algorithm SHA256).Hash -eq $hash })
    if ($same.Count -gt 0) { $candidates = $same }
    return @($candidates | ForEach-Object { $_.Key -replace '/', ' ' } | Sort-Object -Unique)
}

# The list must name the version the installer carries. $Origins says of each program file of another
# maker, by its place, where it comes from (above). Reported are a listed file whose line names something
# else, and any other place in the notices that names one of those packages at another version, such as the
# heading over a licence. A file with no line at all is for Get-UnnoticedPayloadFiles. Pure.
function Get-WrongNotices {
    param([System.Collections.IDictionary] $Origins, [string] $NoticesText)
    $problems = @()
    $onAFilesLine = @{}
    foreach ($relative in $Origins.Keys) {
        $listed = ConvertTo-NoticePlace -RelativePath $relative
        $line = [regex]::Match($NoticesText, '(?mi)^  ' + [regex]::Escape($listed) + '[ \t]+(\S+(?: \S+)*)')
        if (-not $line.Success) { continue }
        $onAFilesLine[$line.Groups[1].Index] = $true
        $from = @($Origins[$relative])
        if ($from -notcontains $line.Groups[1].Value) { $problems += "$listed is from $($from -join ' or '), and the list says $($line.Groups[1].Value)" }
    }
    $versions = @{}
    foreach ($from in @($Origins.Values | ForEach-Object { $_ })) {
        $id, $version = $from -split ' (?=\d\S*$)', 2
        if (-not $version) { continue }
        if (-not $versions.ContainsKey($id)) { $versions[$id] = @() }
        if ($versions[$id] -notcontains $version) { $versions[$id] += $version }
    }
    foreach ($id in @($versions.Keys | Sort-Object)) {
        foreach ($m in [regex]::Matches($NoticesText, '(?<![\w.])' + [regex]::Escape($id) + ' (\d+(?:\.\d+)+(?:-[0-9A-Za-z.-]+)?)')) {
            if ($versions[$id] -contains $m.Groups[1].Value -or $onAFilesLine.ContainsKey($m.Index)) { continue }
            $at = $NoticesText.Substring(0, $m.Index).Split("`n").Count
            $problems += "line $at names $($m.Value), and the installer carries $id $($versions[$id] -join ' and ')"
        }
    }
    return $problems
}

# The name a package's notice file gets under package-notices\: after the repository and commit its
# .nuspec names, which the packages built from one tree share - dotnet-dotnet-297acf9.txt - or, for a
# package that names neither, after the package - Lib-1.0.0.txt.
function Get-NoticeCopyName {
    param([string] $PackageId, [string] $Version, [string] $RepositoryUrl, [string] $Commit)
    $repository = [regex]::Match([string]$RepositoryUrl, '^https?://github\.com/([^/]+)/([^/]+?)(?:\.git)?/?$', 'IgnoreCase')
    if ($repository.Success -and ([string]$Commit -match '^[0-9A-Fa-f]{7,40}$')) {
        return ('{0}-{1}-{2}.txt' -f $repository.Groups[1].Value, $repository.Groups[2].Value, $Commit.Substring(0, 7).ToLowerInvariant())
    }
    return ('{0}-{1}.txt' -f $PackageId, $Version)
}

# One copy of each distinct notice file, under its name, with every package that carries it. Two
# packages whose files would share a name but not their bytes would overwrite each other, so that is a
# problem, never a copy.
function Get-NoticeCopyPlan {
    param([object[]] $Notices)
    $byName = [ordered]@{}
    $problems = @()
    foreach ($n in @($Notices | Sort-Object Name, Package)) {
        if (-not $byName.Contains($n.Name)) {
            $byName[$n.Name] = [pscustomobject]@{ Name = $n.Name; Source = $n.Source; Hash = $n.Hash; Packages = @($n.Package) }
        }
        elseif ($byName[$n.Name].Hash -ne $n.Hash) {
            $problems += ('{0} and {1} carry different notices that would both be {2}' -f $byName[$n.Name].Packages[0], $n.Package, $n.Name)
        }
        else { $byName[$n.Name].Packages += $n.Package }
    }
    return [pscustomobject]@{ Copies = @($byName.Values); Problems = @($problems) }
}

# Each notice file the packages that provide the given file names carry, read from the package folders
# the restore records name: the package, the file, its name under package-notices\ and its SHA-256. A
# package with no notice file adds nothing.
function Get-PackageNotices {
    param([object[]] $AssetsRecords, [string[]] $FileNames)
    $notices = @()
    foreach ($key in (Get-ProvidingPackages -AssetsRecords $AssetsRecords -FileNames $FileNames)) {
        $folder = Get-PackageFolder -AssetsRecords $AssetsRecords -Key $key
        $id, $version = $key -split '/', 2
        $files = @(Get-ChildItem -LiteralPath $folder -File | Where-Object { Test-PackageNoticeFileName -Name $_.Name })
        if ($files.Count -eq 0) { continue }
        $url = ''
        $commit = ''
        $nuspec = @(Get-ChildItem -LiteralPath $folder -File -Filter '*.nuspec')
        if ($nuspec.Count -gt 0) {
            $repository = ([xml][System.IO.File]::ReadAllText($nuspec[0].FullName)).package.metadata.repository
            if ($repository) { $url = [string]$repository.url; $commit = [string]$repository.commit }
        }
        $name = Get-NoticeCopyName -PackageId $id -Version $version -RepositoryUrl $url -Commit $commit
        foreach ($f in $files) {
            $notices += [pscustomobject]@{ Package = "$id $version"; Source = $f.FullName; Name = $name; Hash = (Get-FileHash -LiteralPath $f.FullName -Algorithm SHA256).Hash }
        }
    }
    return $notices
}

# The runtime helper: .NET Framework 4.8, for which -r and --self-contained mean nothing. It runs on the
# Framework that Windows has, before any .NET 11 is on the PC.
function Get-RuntimeSetupPublishArgumentList {
    param([string] $ProjectPath, [string] $Version, [string] $OutputDir)
    $project = $ProjectPath
    if ($project -match '\s') { $project = '"' + $project + '"' }
    $output = $OutputDir
    if ($output -match '\s') { $output = '"' + $output + '"' }
    return @('publish', $project, '-c', 'Release', '-f', 'net48',
        "-p:Version=$Version", '-o', $output, '--disable-build-servers', '--nologo')
}

function Test-ThumbprintText { param([string] $Value) return [bool]($Value -match '^[0-9A-Fa-f]{40}$') }

# ---------------------------------------------------------------------------------------------
# I/O.
# ---------------------------------------------------------------------------------------------

# What is wrong with the staged RegisterAI, or $null when it is the pinned file. Pure: a missing file's
# message names where it comes from, a wrong one's names both hashes.
function Get-RegisterAiMediaProblem {
    param([bool] $Exists, [string] $Path, [string] $Sha256, [long] $Bytes)
    if (-not $Exists) {
        return @"
NOT STAGED: $Path

It is RegisterAI $RegisterAiVersion, which setup, the add-in and OutlookAI Settings run to keep the mail
server registered in the AI apps on the PC. No build downloads it:
Testbed/host/Get-TestbedMedia.ps1 -Id registerai -Execute gets it from
    $RegisterAiSource
or pass -RegisterAiPath.
"@
    }
    if ($Sha256 -ne $RegisterAiSha256 -or $Bytes -ne $RegisterAiBytes) {
        return @"
The staged RegisterAI is not the pinned file.

  expected  $RegisterAiSha256, $RegisterAiBytes bytes (RegisterAI $RegisterAiVersion)
  actual    $Sha256, $Bytes bytes
  file      $Path
"@
    }
    return $null
}

function Resolve-Iscc {
    if ($IsccPath) {
        if (-not (Test-Path -LiteralPath $IsccPath)) { throw "-IsccPath does not exist: $IsccPath" }
        return $IsccPath
    }
    $onPath = Get-Command iscc.exe -CommandType Application -ErrorAction SilentlyContinue
    if ($onPath) { return $onPath.Source }
    foreach ($c in @(
            (Join-Path $env:LOCALAPPDATA 'Programs\Inno Setup 6\ISCC.exe'),
            (Join-Path ${env:ProgramFiles(x86)} 'Inno Setup 6\ISCC.exe'),
            (Join-Path $env:ProgramFiles 'Inno Setup 6\ISCC.exe'))) {
        if (Test-Path -LiteralPath $c) { return $c }
    }
    throw @"
REFUSING TO BUILD: Inno Setup 6's ISCC.exe was not found (PATH, %LOCALAPPDATA%\Programs\Inno Setup 6,
Program Files). It compiles Installer.iss - the product's own installer, the one
every release is built with. Testbed/MEDIA.md says what to install.
Or pass -IsccPath.
"@
}

function Resolve-Dotnet {
    $onPath = @(Get-Command dotnet.exe -CommandType Application -ErrorAction SilentlyContinue)
    if ($onPath.Count -gt 0) { return $onPath[0].Source }
    $c = Join-Path $env:ProgramFiles 'dotnet\dotnet.exe'
    if (Test-Path -LiteralPath $c) { return $c }
    throw 'REFUSING TO BUILD: dotnet.exe was not found (PATH, Program Files\dotnet). The .NET 11 SDK publishes the MCP server this installer carries.'
}

# Called only when guard 3 has found the registration changed: puts back exactly what the snapshot
# recorded, so the PC's Outlook is not left pointed at a build.
function Restore-AddinRegistration {
    param([string[]] $BeforeLines)
    # The key's own values only, not a subkey's, which Select-KeyLines also returns.
    $own = 'HKCU\' + $AddinRegistrationKey + '|'
    $mine = @($BeforeLines | Where-Object { $_ -and $_.StartsWith($own, [System.StringComparison]::OrdinalIgnoreCase) -and -not $_.EndsWith('|<key>') })
    $existedBefore = @(Select-KeyLines -Lines $BeforeLines -KeyPath $AddinRegistrationKey).Count -gt 0
    if (-not $existedBefore) {
        Say "  RESTORE: HKCU\$AddinRegistrationKey did not exist before the build - deleting it"
        [Microsoft.Win32.Registry]::CurrentUser.DeleteSubKeyTree($AddinRegistrationKey, $false)
        return
    }
    $key = [Microsoft.Win32.Registry]::CurrentUser.CreateSubKey($AddinRegistrationKey)
    try {
        $wanted = @{}
        foreach ($line in $mine) {
            $afterPipe = $line.Substring($line.IndexOf('|') + 1)
            $name = $afterPipe.Substring(0, $afterPipe.IndexOf('='))
            $rest = $afterPipe.Substring($afterPipe.IndexOf('=') + 1)
            $kind = $rest.Substring(0, $rest.IndexOf(':'))
            $data = $rest.Substring($rest.IndexOf(':') + 1)
            $wanted[$name] = $true
            if ($kind -eq 'DWord') { $key.SetValue($name, [int]$data, [Microsoft.Win32.RegistryValueKind]::DWord) }
            else { $key.SetValue($name, $data, [Microsoft.Win32.RegistryValueKind]::String) }
            Say "  RESTORE: $name = $data"
        }
        foreach ($name in $key.GetValueNames()) {
            if (-not $wanted.ContainsKey($name)) { $key.DeleteValue($name, $false); Say "  RESTORE: removed $name, which the build added" }
        }
    }
    finally { $key.Close() }
}

# ---------------------------------------------------------------------------------------------
# The run.
# ---------------------------------------------------------------------------------------------
if ($SelfTest -and ($CompareInstalledTargets -or $ReleaseSigningThumbprint)) { throw '-SelfTest runs alone.' }
if ($CompareInstalledTargets -and $ReleaseSigningThumbprint) { throw '-CompareInstalledTargets runs alone.' }
if ($SelfTest) { . (Join-Path $PSScriptRoot 'Publish-AddInPayload.SelfTest.ps1'); exit (Invoke-SelfTest $PSCommandPath) }
if ($CompareInstalledTargets) { exit (Invoke-InstalledTargetsComparison -ScriptName 'Testbed/host/Publish-AddInPayload.ps1') }

if (Test-IsTestbedGuestIdentity -ComputerName $env:COMPUTERNAME -UserName $env:USERNAME) {
    throw "REFUSING TO RUN on '$env:COMPUTERNAME' as '$env:USERNAME': this is a testbed guest's identity. This script builds on the HOST; the guest half is Testbed/guest/Install-OutlookAIAddIn.ps1."
}
if (-not (Test-FourPartVersion $Version)) { throw "-Version '$Version' is not a four-part version (each part 0-65535)." }

$Release = [bool]$ReleaseSigningThumbprint
$releaseCert = $null
if ($Release) {
    if (-not (Test-ThumbprintText $ReleaseSigningThumbprint)) { throw "-ReleaseSigningThumbprint '$ReleaseSigningThumbprint' is not a 40-character certificate thumbprint." }
    if ($Version -eq $DeveloperVersion) { throw "REFUSING: a release build carries its own -Version. $DeveloperVersion is what every developer build carries, and no updater would ever replace it." }
    $releaseCert = Get-Item -LiteralPath "Cert:\CurrentUser\My\$ReleaseSigningThumbprint" -ErrorAction SilentlyContinue
    if (-not $releaseCert) { throw "REFUSING: the release certificate $ReleaseSigningThumbprint is not in Cert:\CurrentUser\My." }
    if (-not $releaseCert.HasPrivateKey) { throw "REFUSING: Cert:\CurrentUser\My\$ReleaseSigningThumbprint has no private key on this machine, so it cannot sign." }
}

if (-not $OutDir) { $OutDir = Join-Path $RepoRoot '.work\testbed-addin-payload' }
if (-not $VstoRuntimePath) { $VstoRuntimePath = Join-Path $RepoRoot '.work\media\vstor_redist.exe' }
if (-not $RegisterAiPath) { $RegisterAiPath = Join-Path $RepoRoot '.work\media\RegisterAI.exe' }
# From PowerShell's own folder: .NET would take the one the process started in.
$OutDir = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutDir)
$outDirProblem = Get-MSBuildPathProblem $OutDir
if ($outDirProblem) { throw "REFUSING: $outDirProblem. Nothing was created, signed or built." }

$workTree = (@(Invoke-NativeCommand { & git -C $RepoRoot rev-parse --show-toplevel 2>$null }) | Out-String).Trim().Replace('/', '\')
if (Test-IsUnderGitWorkTreeButNotWork -Path $OutDir -WorkTreeRoot $workTree) {
    throw "REFUSING: -OutDir $OutDir is inside the git working tree $workTree but not under .work\. A build tree there is one 'git add .' away from being committed."
}

$env:MSBUILDDISABLENODEREUSE = '1'
$env:DOTNET_CLI_TELEMETRY_OPTOUT = '1'

$sourceZip = Join-Path $OutDir 'Source.zip'
$sourceDir = Join-Path $OutDir 'source'
$standInPath = Join-Path $OutDir 'NoHostWrite.targets'
$msbuildLog = Join-Path $OutDir 'msbuild.log'
$installerDir = Join-Path $OutDir 'installer'
$stageDir = Join-Path $OutDir 'stage'
$addinZip = Join-Path $OutDir 'AddIn.zip'
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null

# ---------------------------------------------------------------------------------------------
Say '== Toolchain =='
$msbuild = Resolve-MSBuild
$iscc = Resolve-Iscc
$vstoTargets = @(Find-InstalledVstoTargets)
$msbuildVersion = (@(Invoke-NativeCommand { & $msbuild -version -nologo 2>$null }) | Select-Object -Last 1)
Say "  MSBuild  $msbuild ($msbuildVersion)"
Say "  ISCC     $iscc"
if ($vstoTargets.Count -gt 0) { Say "  VSTO     $($vstoTargets[0])" }
else { throw 'REFUSING TO BUILD: vswhere found no VSTO build targets (OfficeTools\Microsoft.VisualStudio.Tools.Office.targets) in any Visual Studio with the Office workload.' }
# Keep that else right behind its if: lines in between would make it the else of something else. The
# self-test checks it in this file's own syntax tree.
$dotnet = $null
if ($Release -or $WithServer) {
    $dotnet = Resolve-Dotnet
    Say "  dotnet   $dotnet"
}

# ---------------------------------------------------------------------------------------------
Say ''
Say '== Media: the VSTO runtime =='
if (-not (Test-Path -LiteralPath $VstoRuntimePath)) {
    throw @"
NOT STAGED: $VstoRuntimePath

It is the Visual Studio 2010 Tools for Office runtime redistributable, the same file every release
compiles into its installer. No build downloads it: Testbed/host/Get-TestbedMedia.ps1 -Id vsto-runtime
-Execute gets it from
    $VstoRuntimeSource
or pass -VstoRuntimePath.
"@
}
$vstoHash = (Get-FileHash -LiteralPath $VstoRuntimePath -Algorithm SHA256).Hash
$vstoLength = (Get-Item -LiteralPath $VstoRuntimePath).Length
if ($vstoHash -ne $VstoRuntimeSha256 -or $vstoLength -ne $VstoRuntimeBytes) {
    throw @"
The staged VSTO runtime is not the pinned file.

  expected  $VstoRuntimeSha256, $VstoRuntimeBytes bytes
  actual    $vstoHash, $vstoLength bytes
  file      $VstoRuntimePath

The pin is every release's: this script builds them (Tools/Publish-Release.ps1).
"@
}
$vstoSignature = Get-AuthenticodeSignature -LiteralPath $VstoRuntimePath
Say "  $VstoRuntimePath"
Say "  sha256 $vstoHash, $vstoLength bytes - MATCHES the pin"
Say "  signed $($vstoSignature.Status) by $($vstoSignature.SignerCertificate.Subject)"

if ($Release -or $WithServer) {
    Say ''
    Say '== Media: RegisterAI =='
    $registerAiExists = Test-Path -LiteralPath $RegisterAiPath -PathType Leaf
    $registerAiHash = ''
    $registerAiLength = 0
    if ($registerAiExists) {
        $registerAiHash = (Get-FileHash -LiteralPath $RegisterAiPath -Algorithm SHA256).Hash
        $registerAiLength = (Get-Item -LiteralPath $RegisterAiPath).Length
    }
    $registerAiProblem = Get-RegisterAiMediaProblem -Exists $registerAiExists -Path $RegisterAiPath -Sha256 $registerAiHash -Bytes $registerAiLength
    if ($registerAiProblem) { throw $registerAiProblem }
    Say "  $RegisterAiPath"
    Say "  sha256 $registerAiHash, $registerAiLength bytes - MATCHES the pin (RegisterAI $RegisterAiVersion)"
}

# ---------------------------------------------------------------------------------------------
Say ''
Say '== Source, from a commit =='
$commit = (@(Invoke-NativeCommand { & git -C $RepoRoot rev-parse --verify "$Ref^{commit}" 2>&1 }) | Out-String).Trim()
if ($LASTEXITCODE -ne 0 -or -not (Test-CommitText $commit)) { throw "git could not resolve '$Ref' to a commit in $RepoRoot - $commit" }
$dirty = @(Invoke-NativeCommand { & git -C $RepoRoot status --porcelain })
if ($dirty.Count -gt 0) {
    Say "  NOTE the working tree has $($dirty.Count) uncommitted change(s). They are NOT in this build - it is"
    Say '       built from a commit on purpose. Commit first if the guest is meant to see them.'
}
foreach ($p in @($sourceZip, $sourceDir, $installerDir, $stageDir)) {
    if (Test-Path -LiteralPath $p) { Remove-Item -LiteralPath $p -Recurse -Force }
}
Invoke-NativeCommand { & git -C $RepoRoot archive --format=zip -o $sourceZip $commit }
if ($LASTEXITCODE -ne 0) { throw "git archive failed (exit $LASTEXITCODE)." }
# The framework's own zip, not Expand-Archive and Compress-Archive: Windows PowerShell 5.1 started from
# PowerShell 7 loads 7's Archive module for those.
Add-Type -AssemblyName System.IO.Compression.FileSystem
[System.IO.Compression.ZipFile]::ExtractToDirectory($sourceZip, $sourceDir)
Say "  $Ref = $commit"
if ($Release) {
    # In the build tree only; the commit keeps 99.99.99.0.
    $assemblyInfo = Join-Path $sourceDir 'Properties\AssemblyInfo.cs'
    $infoBytes = [System.IO.File]::ReadAllBytes($assemblyInfo)
    $infoHasBom = ($infoBytes.Length -ge 3 -and $infoBytes[0] -eq 0xEF -and $infoBytes[1] -eq 0xBB -and $infoBytes[2] -eq 0xBF)
    $stampedInfo = Set-AssemblyInfoVersion -Text ([System.IO.File]::ReadAllText($assemblyInfo)) -Version $Version
    if ($null -eq $stampedInfo) { throw "Properties/AssemblyInfo.cs at $commit has no AssemblyVersion or no AssemblyFileVersion to stamp." }
    [System.IO.File]::WriteAllText($assemblyInfo, $stampedInfo, (New-Object System.Text.UTF8Encoding($infoHasBom)))
    Say "  Properties/AssemblyInfo.cs stamped $Version in the build tree"
}

$project = Join-Path $sourceDir 'OutlookAI.csproj'
if (-not (Test-Path -LiteralPath $project)) { throw "The archive has no OutlookAI.csproj at its root - $sourceDir" }
$addinSources = @(Get-ChildItem -LiteralPath $sourceDir -Filter '*.cs' -File | ForEach-Object { Get-Content -LiteralPath $_.FullName -Raw }) +
    @(foreach ($d in @('Services', 'TaskPane')) { Get-ChildItem -LiteralPath (Join-Path $sourceDir $d) -Filter '*.cs' -File -ErrorAction SilentlyContinue | ForEach-Object { Get-Content -LiteralPath $_.FullName -Raw } })
$regions = Find-FormRegionDeclarations -SourceTexts $addinSources
if ($regions.Count -gt 0) {
    throw "REFUSING TO BUILD: this commit declares an Outlook form region ($($regions -join ', ')). The RegisterFormRegions stand-in would then drop it from the add-in manifest, and the guest would test a different add-in than the one released. Teach this script about form regions first."
}

Copy-Item -LiteralPath $VstoRuntimePath -Destination (New-Item -ItemType Directory -Force -Path (Join-Path $sourceDir 'Redist')).FullName -Force

# ---------------------------------------------------------------------------------------------
Say ''
Say '== Guard 3, before: snapshotting the host =='
$before = Get-HostSnapshot
Say "  $(@($before).Count) line(s) across $($WatchedRegistry.Count) HKCU key(s) and $($WatchedCertStores.Count) certificate store(s)"

Set-Content -LiteralPath $standInPath -Value (Get-NoHostWriteTargets -WrittenBy 'Testbed/host/Publish-AddInPayload.ps1') -Encoding UTF8

$cert = $null
$thumb = $null
$built = $false
$buildProblems = @()
$signingKeyXml = $null
try {
    Say ''
    if ($Release) {
        Say '== The release signing certificate - already here; nothing is created and nothing deleted =='
        $cert = $releaseCert
        $thumb = [string]$cert.Thumbprint
        Say "  Cert:\CurrentUser\My\$thumb  $($cert.Subject), valid until $($cert.NotAfter.ToString('yyyy-MM-dd'))"
    }
    else {
        Say '== A throwaway signing certificate, for this build only =='
        $cert = New-SelfSignedCertificate -Type CodeSigningCert -Subject $ThrowawaySubject `
            -FriendlyName "OutlookAI testbed build $commit - throwaway, deleted after signing" `
            -CertStoreLocation 'Cert:\CurrentUser\My' -NotAfter (Get-Date).AddYears(10)
        $thumb = [string]$cert.Thumbprint
        Say "  Cert:\CurrentUser\My\$thumb"
    }

    # A release stamps its version into OutlookAI.Core.AddIn.dll as well (THE RELEASE BUILD, above).
    $libraryVersion = $null
    if ($Release) { $libraryVersion = $Version }
    $msbuildArgs = Get-MSBuildArgumentList -ProjectPath $project -Thumbprint $thumb -StandInTargets $standInPath `
        -ApplicationVersion $Version -FileLog $msbuildLog -AssemblyVersion $libraryVersion

    Say ''
    Say '== Guard 1, proven before anything runs: MSBuild evaluates the chain =='
    # The same global properties, evaluated only: no target executes and nothing is restored.
    $evalArgs = Get-MSBuildEvaluationArgumentList -BuildArguments $msbuildArgs
    $eval = Invoke-Logged -FilePath $msbuild -ArgumentList $evalArgs -LogStem (Join-Path $OutDir 'msbuild-evaluate') -TimeoutMinutes 5 -WorkingDirectory $sourceDir
    $evaluated = ''
    if (Test-Path -LiteralPath $eval.Out) { $evaluated = (Get-Content -LiteralPath $eval.Out -Raw) }
    $chainProblems = @()
    if ($eval.ExitCode -ne 0) { $chainProblems += "MSBuild could not evaluate the project (exit $($eval.ExitCode)); see $($eval.Out)" }
    else { $chainProblems += @(Test-EvaluatedPrepareForRun $evaluated) }
    if ($chainProblems.Count -gt 0) {
        Show-LogTail $eval.Out 20
        throw ('REFUSING TO BUILD: ' + ($chainProblems -join ' '))
    }
    Say "  PrepareForRunDependsOn = $(($evaluated -replace '\s', ''))"

    Say ''
    Say '== Build, with guards 1 and 2 =='
    Say "  msbuild $($msbuildArgs -join ' ')"
    $build = Invoke-Logged -FilePath $msbuild -ArgumentList $msbuildArgs -LogStem (Join-Path $OutDir 'msbuild-console') -TimeoutMinutes $BuildTimeoutMinutes -WorkingDirectory $sourceDir
    if ($build.TimedOut -or $build.ExitCode -ne 0) {
        Show-LogTail $build.Out 40
        $buildProblems += "MSBuild exited $($build.ExitCode) (timed out: $($build.TimedOut)). Full log: $msbuildLog"
    }
    else {
        $logText = ''
        if (Test-Path -LiteralPath $msbuildLog) { $logText = Get-Content -LiteralPath $msbuildLog -Raw }
        $sentinels = Test-StandInSentinels -LogText $logText
        foreach ($n in $sentinels.Notes) { Say "  NOTE $n" }
        if (-not $sentinels.Ok) { $buildProblems += $sentinels.Problems }
        else { Say '  both scheduled stand-ins logged; the registration target was not scheduled' }

        # The files the manifest names go beside it, without their .deploy: a |vstolocal registration
        # loads them from there.
        $publish = Join-Path $sourceDir 'publish'
        $appFiles = Join-Path $publish 'Application Files'
        $verDirs = @(Get-ChildItem -LiteralPath $appFiles -Directory -ErrorAction SilentlyContinue)
        if ($verDirs.Count -ne 1) { $buildProblems += "Expected exactly one versioned folder under $appFiles, found $($verDirs.Count)." }
        else {
            Get-ChildItem -LiteralPath $verDirs[0].FullName -File | Where-Object { $_.Name -ne 'OutlookAI.vsto' } | ForEach-Object {
                Copy-Item -LiteralPath $_.FullName -Destination (Join-Path $publish ($_.Name -replace '\.deploy$', '')) -Force
            }
            foreach ($required in @('OutlookAI.vsto', 'OutlookAI.dll.manifest', 'OutlookAI.dll', 'OutlookAI.Core.AddIn.dll')) {
                if (-not (Test-Path -LiteralPath (Join-Path $publish $required))) { $buildProblems += "Missing after flatten: publish\$required" }
            }
            # The assembly next to the manifest is the one the registration loads, so any version but the
            # release's is a dead add-in; its library gets the version from a property of the build.
            foreach ($own in @('OutlookAI.dll', 'OutlookAI.Core.AddIn.dll')) {
                if (-not $Release -or -not (Test-Path -LiteralPath (Join-Path $publish $own))) { continue }
                $dllVersion = (Get-Item -LiteralPath (Join-Path $publish $own)).VersionInfo.FileVersion
                if ($dllVersion -ne $Version) { $buildProblems += "The flattened $own is $dllVersion, not $Version." }
                else { Say "  publish\$own carries $dllVersion" }
            }
            # The public half only, DER. The installer imports it into the user's TrustedPublisher store.
            [System.IO.File]::WriteAllBytes((Join-Path $publish 'OutlookAI.cer'),
                $cert.Export([System.Security.Cryptography.X509Certificates.X509ContentType]::Cert))
            $signingKeyXml = Get-ManifestSigningKeyXml -ManifestXml (Get-Content -LiteralPath (Join-Path $publish 'OutlookAI.vsto') -Raw)
            $built = ($buildProblems.Count -eq 0)
        }
    }
}
finally {
    # Never the release key: it was here before the build and stays.
    if ($thumb -and -not $Release) { Remove-ThrowawayCertificate -Thumbprint $thumb -Subject $ThrowawaySubject }
}

# ---------------------------------------------------------------------------------------------
Say ''
Say '== Guard 3, after: nothing of this build may remain on the host =='
$after = Get-HostSnapshot
$modulus = $null
if ($signingKeyXml) { $modulus = [regex]::Match($signingKeyXml, '<Modulus>([^<]+)</Modulus>').Groups[1].Value }
$footprints = @(Find-HostTraces -Before $before -After $after -BuildDirectory $OutDir -Thumbprint $thumb -ModulusBase64 $modulus -KeyExistedBefore:$Release)
$regBefore = @(Select-KeyLines -Lines $before -KeyPath $AddinRegistrationKey)
$regAfter = @(Select-KeyLines -Lines $after -KeyPath $AddinRegistrationKey)
$regDiff = Compare-HostSnapshot -Before $regBefore -After $regAfter
$allDiff = Compare-HostSnapshot -Before $before -After $after
$hostFailures = @()
if ($footprints.Count -gt 0) {
    $hostFailures += 'traces of this build are on the host:'
    $hostFailures += @($footprints | ForEach-Object { '    ' + $_ })
}
if (-not $regDiff.Same) {
    $hostFailures += "the OutlookAI add-in registration CHANGED during the build (HKCU\$AddinRegistrationKey):"
    $hostFailures += @($regDiff.Removed | ForEach-Object { '    was: ' + $_ })
    $hostFailures += @($regDiff.Added | ForEach-Object { '    now: ' + $_ })
    Restore-AddinRegistration -BeforeLines $before
}
if ($hostFailures.Count -gt 0) {
    foreach ($l in $hostFailures) { Say "  FAIL $l" }
    throw 'REFUSING TO STAGE: the host was touched by the build (above). Nothing was packaged.'
}
if (-not $allDiff.Same) {
    Say '  WARN something else under the watched keys changed while the build ran. Nothing of this build is in'
    Say '       it, so the likeliest writer is this PC''s own Outlook; read it anyway:'
    foreach ($l in $allDiff.Removed) { Say "         - $l" }
    foreach ($l in $allDiff.Added) { Say "         + $l" }
}
else {
    Say "  UNCHANGED: $(@($after).Count) line(s), identical before and after"
}
if (-not $built) {
    foreach ($p in $buildProblems) { Say "  FAIL $p" }
    throw 'The build did not produce a usable add-in (above). The host is untouched; nothing was packaged.'
}

# ---------------------------------------------------------------------------------------------
if ($Release -or $WithServer) {
    Say ''
    Say '== MCP server, its runtime helper and RegisterAI, into the same tree =='
    $serverOut = Join-Path $sourceDir 'publish\McpServer'
    $serverProject = Join-Path $sourceDir 'McpServer\OutlookAI.McpServer\OutlookAI.McpServer.csproj'
    $publishArgs = Get-ServerPublishArgumentList -ProjectPath $serverProject -Version $Version -OutputDir $serverOut
    Say "  dotnet $($publishArgs -join ' ')"
    $serverPublish = Invoke-Logged -FilePath $dotnet -ArgumentList $publishArgs -LogStem (Join-Path $OutDir 'dotnet-publish') -TimeoutMinutes $BuildTimeoutMinutes -WorkingDirectory $sourceDir
    if ($serverPublish.TimedOut -or $serverPublish.ExitCode -ne 0) {
        Show-LogTail $serverPublish.Out 40
        throw "dotnet publish of the MCP server exited $($serverPublish.ExitCode) (timed out: $($serverPublish.TimedOut))."
    }
    # Both executables: the COM host comes in by ProjectReference, and nothing else would notice that it
    # is missing or unstamped. The mail tools would then fail on their first call.
    foreach ($name in $ServerExecutables) {
        $exe = Join-Path $serverOut $name
        if (-not (Test-Path -LiteralPath $exe)) { throw "$name is missing from the MCP server publish output." }
        $stamped = (Get-Item -LiteralPath $exe).VersionInfo.FileVersion
        if ($stamped -ne $Version) { throw "$name is stamped $stamped, not $Version." }
        Say "  $name $stamped"
    }

    # The helper Installer.iss runs to set up the server's .NET runtime.
    $setupOut = Join-Path $sourceDir 'publish\RuntimeSetup'
    $setupProject = Join-Path $sourceDir 'McpServer\OutlookAI.RuntimeSetup\OutlookAI.RuntimeSetup.csproj'
    $setupArgs = Get-RuntimeSetupPublishArgumentList -ProjectPath $setupProject -Version $Version -OutputDir $setupOut
    Say "  dotnet $($setupArgs -join ' ')"
    $setupPublish = Invoke-Logged -FilePath $dotnet -ArgumentList $setupArgs -LogStem (Join-Path $OutDir 'dotnet-publish-runtimesetup') -TimeoutMinutes $BuildTimeoutMinutes -WorkingDirectory $sourceDir
    if ($setupPublish.TimedOut -or $setupPublish.ExitCode -ne 0) {
        Show-LogTail $setupPublish.Out 40
        throw "dotnet publish of the runtime helper exited $($setupPublish.ExitCode) (timed out: $($setupPublish.TimedOut))."
    }
    $setupExe = Join-Path $setupOut $RuntimeSetupExecutable
    if (-not (Test-Path -LiteralPath $setupExe)) { throw "$RuntimeSetupExecutable is missing from the runtime helper's publish output." }
    $setupStamped = (Get-Item -LiteralPath $setupExe).VersionInfo.FileVersion
    if ($setupStamped -ne $Version) { throw "$RuntimeSetupExecutable is stamped $setupStamped, not $Version." }
    Say "  $RuntimeSetupExecutable $setupStamped"

    # RegisterAI, which that helper runs: the staged file, checked again once copied.
    $registerAiOut = New-Item -ItemType Directory -Force -Path (Join-Path $sourceDir ('publish\' + $RegisterAiPublishFolder))
    $registerAiCopy = Join-Path $registerAiOut.FullName $RegisterAiFileName
    Copy-Item -LiteralPath $RegisterAiPath -Destination $registerAiCopy -Force
    if ((Get-FileHash -LiteralPath $registerAiCopy -Algorithm SHA256).Hash -ne $RegisterAiSha256) { throw "The copy of RegisterAI at $registerAiCopy does not hash to the pin." }
    Say "  $RegisterAiPublishFolder\$RegisterAiFileName $RegisterAiVersion"
    $payloadMb = [math]::Round((Get-ChildItem -LiteralPath (Join-Path $sourceDir 'publish') -Recurse -File | Measure-Object Length -Sum).Sum / 1MB, 2)
    Say "  total uncompressed payload $payloadMb MB"
}

# ---------------------------------------------------------------------------------------------
Say ''
Say '== Licence notices: every program file of another maker is named in THIRD-PARTY-NOTICES.txt =='
$noticesPath = Join-Path $sourceDir 'THIRD-PARTY-NOTICES.txt'
if (-not (Test-Path -LiteralPath $noticesPath) -or -not (Test-InstallerCarriesNotices -InstallerText ([System.IO.File]::ReadAllText((Join-Path $sourceDir 'Installer.iss'))))) {
    throw "REFUSING TO BUILD: the installer of $commit does not put THIRD-PARTY-NOTICES.txt in OutlookAI's folder."
}
$publishRoot = Join-Path $sourceDir 'publish'
# The packages' own notices: each distinct one, byte for byte, from the package folders this build
# restored from, found through the restore records the builds above left.
$assetsRecords = @(Get-ChildItem -LiteralPath $sourceDir -Recurse -File -Filter 'project.assets.json' |
    Where-Object { -not $_.FullName.StartsWith($publishRoot + '\', [System.StringComparison]::OrdinalIgnoreCase) } |
    ForEach-Object { [System.IO.File]::ReadAllText($_.FullName) | ConvertFrom-Json })
$programNames = @(Get-ChildItem -LiteralPath $publishRoot -Recurse -File | Where-Object { Test-ForeignProgramFile -RelativePath $_.Name } |
    ForEach-Object { $_.Name -replace '\.deploy$', '' } | Sort-Object -Unique)
$plan = Get-NoticeCopyPlan -Notices @(Get-PackageNotices -AssetsRecords $assetsRecords -FileNames $programNames)
if ($plan.Problems.Count -gt 0) { throw ('REFUSING TO BUILD: ' + ($plan.Problems -join '; ') + '.') }
$noticesOut = Join-Path $publishRoot $PackageNoticesFolder
foreach ($c in $plan.Copies) {
    New-Item -ItemType Directory -Force -Path $noticesOut | Out-Null
    $copy = Join-Path $noticesOut $c.Name
    Copy-Item -LiteralPath $c.Source -Destination $copy -Force
    if ((Get-FileHash -LiteralPath $copy -Algorithm SHA256).Hash -ne $c.Hash) { throw "The copy of $($c.Source) at $copy is not the package's file." }
    Say ('  {0}\{1} - the notice {2} package(s) carry: {3}' -f $PackageNoticesFolder, $c.Name, @($c.Packages).Count, (@($c.Packages) -join ', '))
}
$payloadFiles = @(Get-ChildItem -LiteralPath $publishRoot -Recurse -File | ForEach-Object { $_.FullName.Substring($publishRoot.Length + 1) })
$unnoticed = @(Get-UnnoticedPayloadFiles -RelativePaths $payloadFiles -NoticesText ([System.IO.File]::ReadAllText($noticesPath)))
if ($unnoticed.Count -gt 0) {
    throw ("REFUSING TO BUILD: the installer would carry {0} file(s) of other makers that THIRD-PARTY-NOTICES.txt does not name: {1}. Add each by its place in OutlookAI's folder - a program file with its package's licence reproduced in full, a package's own notice with the packages that carry it." -f $unnoticed.Count, ($unnoticed -join ', '))
}
$foreign = @($payloadFiles | Where-Object { Test-ForeignProgramFile -RelativePath $_ })
$origins = [ordered]@{}
$provided = Get-ProvidedFiles -AssetsRecords $assetsRecords -FileNames $programNames
foreach ($f in $foreign) { $origins[$f] = @(Get-PayloadFileOrigins -AssetsRecords $assetsRecords -Provided $provided -Path (Join-Path $publishRoot $f)) }
$registerAiPlace = "$RegisterAiPublishFolder\$RegisterAiFileName"
if ($origins.Contains($registerAiPlace)) { $origins[$registerAiPlace] = @("RegisterAI $RegisterAiVersion") }
$wrong = @(Get-WrongNotices -Origins $origins -NoticesText ([System.IO.File]::ReadAllText($noticesPath)))
if ($wrong.Count -gt 0) {
    throw ('REFUSING TO BUILD: THIRD-PARTY-NOTICES.txt names another version or source than the installer carries, in {0} place(s): {1}. Correct each, and look whether the licence reproduced there is still that version''s.' -f $wrong.Count, ($wrong -join '; '))
}
Say "  OK  $($foreign.Count) program file(s) of other makers and $(@($plan.Copies).Count) package notice(s), every one named there, each file with the version it is"

# ---------------------------------------------------------------------------------------------
Say ''
Say '== Installer, from the same tree =='
New-Item -ItemType Directory -Force -Path $installerDir | Out-Null
$isccArgs = @("/DMyAppVersion=$Version", ('"/O' + $installerDir + '"'), ('"' + (Join-Path $sourceDir 'Installer.iss') + '"'))
$compile = Invoke-Logged -FilePath $iscc -ArgumentList $isccArgs -LogStem (Join-Path $OutDir 'iscc') -TimeoutMinutes 10 -WorkingDirectory $sourceDir
$installer = Join-Path $installerDir "OutlookAI-v$Version.exe"
if ($compile.TimedOut -or $compile.ExitCode -ne 0 -or -not (Test-Path -LiteralPath $installer)) {
    Show-LogTail $compile.Out 40
    throw "ISCC exited $($compile.ExitCode) and did not produce $installer."
}
Say "  $installer  $([math]::Round((Get-Item -LiteralPath $installer).Length / 1MB, 1)) MB"

if ($Release) {
    Say ''
    Say "RELEASE BUILD DONE, UNSIGNED: $installer"
    Say "  sha256 $((Get-FileHash -LiteralPath $installer -Algorithm SHA256).Hash)"
    Say '  Signing and publishing it are Tools/Publish-Release.ps1''s. No guest manifest and no AddIn.zip were made.'
    exit 0
}

# ---------------------------------------------------------------------------------------------
Say ''
Say '== Manifest and package =='
$publish = Join-Path $sourceDir 'publish'
$manifest = [ordered]@{
    schema      = 1
    producedBy  = 'Testbed/host/Publish-AddInPayload.ps1'
    commit      = $commit
    ref         = $Ref
    version     = $Version
    builtUtc    = [DateTime]::UtcNow.ToString('o')
    installer   = [ordered]@{
        file   = [System.IO.Path]::GetFileName($installer)
        sha256 = (Get-FileHash -LiteralPath $installer -Algorithm SHA256).Hash
        bytes  = (Get-Item -LiteralPath $installer).Length
    }
    addin       = [ordered]@{
        'OutlookAI.dll'          = (Get-FileHash -LiteralPath (Join-Path $publish 'OutlookAI.dll') -Algorithm SHA256).Hash
        'OutlookAI.vsto'         = (Get-FileHash -LiteralPath (Join-Path $publish 'OutlookAI.vsto') -Algorithm SHA256).Hash
        'OutlookAI.dll.manifest' = (Get-FileHash -LiteralPath (Join-Path $publish 'OutlookAI.dll.manifest') -Algorithm SHA256).Hash
    }
    signing     = [ordered]@{
        subject          = $ThrowawaySubject
        thumbprint       = $thumb
        publicKeyXml     = $signingKeyXml
        privateKeyExists = $false
    }
    vstoRuntime = [ordered]@{
        file   = 'vstor_redist.exe'
        sha256 = $VstoRuntimeSha256
        bytes  = $VstoRuntimeBytes
    }
    # The files the add-in and the mail server agree through, as this commit has them. The guest
    # compares them with the suite it will run: when they are equal, the tests read the names this add-in
    # writes, whatever commits the two were built from.
    contract    = [ordered]@{}
    toolchain   = [ordered]@{
        msbuild = [string]$msbuildVersion
        iscc    = (Split-Path -Leaf (Split-Path -Parent $iscc))
    }
    # Written only for a build that left nothing behind: any trace of it on this machine stopped the script above.
    hostUntouched = [ordered]@{ linesCompared = @($after).Count }
}
foreach ($rel in $ContractFiles) {
    $manifest.contract[$rel] = (Get-FileHash -LiteralPath (Join-Path $sourceDir ($rel.Replace('/', '\'))) -Algorithm SHA256).Hash
}
if ($WithServer) {
    $manifest['registerAi'] = [ordered]@{
        file    = "$RegisterAiPublishFolder\$RegisterAiFileName"
        version = $RegisterAiVersion
        sha256  = $RegisterAiSha256
        bytes   = $RegisterAiBytes
    }
}
$shape = Test-PayloadManifestShape ([pscustomobject]($manifest | ConvertTo-Json -Depth 6 | ConvertFrom-Json)) $VstoRuntimeSha256 $ContractFiles
if ($shape.Count -gt 0) { throw ('The manifest this script just built is malformed: ' + ($shape -join '; ')) }

New-Item -ItemType Directory -Force -Path $stageDir | Out-Null
Copy-Item -LiteralPath $installer -Destination $stageDir -Force
Set-Content -LiteralPath (Join-Path $stageDir $ManifestFileName) -Value ($manifest | ConvertTo-Json -Depth 6) -Encoding UTF8
if (Test-Path -LiteralPath $addinZip) { Remove-Item -LiteralPath $addinZip -Force }
# The stage folder's contents, at the root of the zip.
[System.IO.Compression.ZipFile]::CreateFromDirectory($stageDir, $addinZip)
Say "  AddIn.zip  $([math]::Round((Get-Item -LiteralPath $addinZip).Length / 1MB, 1)) MB  (commit $commit)"

# ---------------------------------------------------------------------------------------------
Say ''
Say 'Copy in - one machine at a time, and say which (Testbed/README.md section 4a):'
Say "  pwsh -File Testbed/host/Copy-ToGuest.ps1 -VMName <guest> -Path $addinZip -Destination C:\OutlookAI-Q5\AddIn.zip"
Say "  pwsh -File Testbed/host/Copy-ToGuest.ps1 -VMName <guest> -Path $VstoRuntimePath -Destination $GuestMediaRoot\vstor_redist.exe"
Say ''
Say 'Then on the guest - PowerShell Direct is fine for the unpacking, NOT for the two phases, which run in'
Say 'session 1: the install elevated (the task''s default), the first run NOT elevated (Testbed/README.md section 1,'
Say 'steps 5b and 7c - on the unindexed guest, the first run only once its index exclusion is in place):'
Say "  Expand-Archive C:\OutlookAI-Q5\AddIn.zip -DestinationPath $GuestAddInRoot -Force"
Say "  .\Register-InteractiveTask.ps1 -Script ""& 'C:\OutlookAI-Q5\Install-OutlookAIAddIn.ps1' -Phase Install -Execute"""
Say "  .\Register-InteractiveTask.ps1 -RunLevel Limited -Script ""& 'C:\OutlookAI-Q5\Install-OutlookAIAddIn.ps1' -Phase FirstRun -Execute"""
Say ''
Say 'The indexed and the unindexed guest both need it: a live test that declares only Requires=AddInRegistry runs'
Say 'on both, and fails where the add-in has not run.'
