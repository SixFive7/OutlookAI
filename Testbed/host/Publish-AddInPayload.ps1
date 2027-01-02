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
    installer. The add-in and the mail server agree about those registry values through one file, Core's
    AddIn/AddInServerContract.cs, and the suite on the guest is built from a commit by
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

    The add-in references McpServer/OutlookAI.Core, so the build restores Core's packages first and the
    add-in's folder gets OutlookAI.Core.dll and System.Reflection.DispatchProxy.dll as well. The restore
    writes inside the build tree and in NuGet's own caches under the user profile.

    The release build (-ReleaseSigningThumbprint) is for Tools/Publish-Release.ps1, which builds every
    release through this script, so that the three guards hold there too. It differs in this:
      * the manifests are signed with that certificate, which is already in Cert:\CurrentUser\My with its
        private key, and no certificate is made or deleted. Guard 3 then counts the key's thumbprint and
        public key as a trace only on lines the build added, because the key belongs on the host. The
        build directory counts wherever it appears;
      * Properties/AssemblyInfo.cs is stamped with -Version, and the OutlookAI.dll and OutlookAI.Core.dll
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

# The files through which the add-in and the mail server agree: OutlookAI.Core's, which both use, the
# add-in from the Core.dll beside it. The manifest carries their hashes;
# Testbed/guest/Install-OutlookAIAddIn.ps1 holds the same list.
$ContractFiles = @('McpServer/OutlookAI.Core/AddIn/AddInServerContract.cs', 'McpServer/OutlookAI.Core/AddIn/OfficeSettingKeys.cs')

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

# Whether a tree's Installer.iss puts THIRD-PARTY-NOTICES.txt in OutlookAI's folder. -Ref can name a
# commit whose installer carries no notices, and there is then nothing to hold it to.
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
# package that names neither, after the package - System.Reflection.DispatchProxy-4.7.1.txt.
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
# The self-test.
# ---------------------------------------------------------------------------------------------
function Invoke-SelfTest {
    Start-SelfTest

    # Compared with -ceq and searched with String.Contains, never with -like: a bracket in a -like
    # pattern is a character class, and such a check passes on text it does not hold.

    Write-Host '== host identity guard =='
    Assert-SelfTestEqual 'the maintainer workstation is not a guest' $false (Test-IsTestbedGuestIdentity -ComputerName 'DEV-PC' -UserName 'devuser')
    Assert-SelfTestEqual 'an OAI- machine is a guest' $true (Test-IsTestbedGuestIdentity -ComputerName 'OAI-INDEXED' -UserName 'someone')
    Assert-SelfTestEqual 'the prefix is case-insensitive' $true (Test-IsTestbedGuestIdentity -ComputerName 'oai-unindexed' -UserName 'x')
    Assert-SelfTestEqual 'vmadmin anywhere is a guest' $true (Test-IsTestbedGuestIdentity -ComputerName 'DEV-PC' -UserName 'vmadmin')

    Write-Host ''
    Write-Host '== version =='
    Assert-SelfTestEqual 'the developer version is accepted' $true (Test-FourPartVersion '99.99.99.0')
    Assert-SelfTestEqual 'three parts are refused' $false (Test-FourPartVersion '3.1.0')
    Assert-SelfTestEqual 'a part over 65535 is refused' $false (Test-FourPartVersion '1.2.3.70000')
    Assert-SelfTestEqual 'text is refused' $false (Test-FourPartVersion '1.2.3.x')

    Write-Host ''
    Write-Host '== guard 1: RegisterOfficeAddin is not scheduled =='
    $chain = Get-PrepareForRunOverride
    Assert-SelfTestEqual 'the chain is exactly the VSTO one minus registration' 'CopyFilesToOutputDirectory;VisualStudioForApplicationsBuild' $chain
    Assert-SelfTestEqual 'the chain does not name RegisterOfficeAddin' $false ($chain.Contains('RegisterOfficeAddin'))

    Write-Host ''
    Write-Host '== guard 2: the stand-in targets =='
    $targets = Get-NoHostWriteTargets -WrittenBy 'Testbed/host/Publish-AddInPayload.ps1'
    $doc = New-Object System.Xml.XmlDocument
    $parsed = $true
    try { $doc.LoadXml($targets) } catch { $parsed = $false }
    Assert-SelfTestEqual 'the generated targets file is well-formed XML' $true $parsed
    if ($parsed) {
        $ns = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
        $ns.AddNamespace('m', 'http://schemas.microsoft.com/developer/msbuild/2003')
        $tasks = $doc.SelectNodes('//m:UsingTask', $ns)
        Assert-SelfTestEqual 'it declares exactly three tasks' 3 $tasks.Count
        foreach ($t in $tasks) {
            $name = $t.GetAttribute('TaskName')
            Assert-SelfTestEqual "$name overrides (Override=true)" 'true' $t.GetAttribute('Override')
            Assert-SelfTestEqual "$name is an inline task" 'RoslynCodeTaskFactory' $t.GetAttribute('TaskFactory')
            $declared = @($t.SelectNodes('m:ParameterGroup/*', $ns) | ForEach-Object { $_.LocalName })
            foreach ($p in $StandInTasks[$name].Parameters) {
                Assert-SelfTestEqual "$name declares $p" $true ($declared -contains $p)
            }
            $code = $t.SelectSingleNode('m:Task/m:Code', $ns).InnerText
            Assert-SelfTestEqual "$name only logs" $true ($code.Contains('Log.LogMessage') -and -not $code.Contains('Registry') -and -not $code.Contains('File.'))
            Assert-SelfTestEqual "$name logs the sentinel" $true ($code.Contains("$StandInSentinel`: $name did not run"))
        }
        Assert-SelfTestEqual 'the output of RegisterFormRegions is declared as an output' 'true' ($doc.SelectSingleNode("//m:UsingTask[@TaskName='RegisterFormRegions']/m:ParameterGroup/m:FormRegionNamesAndMessageClasses", $ns).GetAttribute('Output'))
        $import = $doc.SelectSingleNode('//m:Import', $ns)
        Assert-SelfTestEqual 'the machine hook it replaces is chained, from MSBuild''s own expression' '$(MSBuildExtensionsPath)\v$(MSBuildToolsVersion)\Custom.Before.Microsoft.Common.targets' $import.GetAttribute('Project')
        Assert-SelfTestEqual 'and only when it exists' $true ($import.GetAttribute('Condition').StartsWith('Exists('))
    }

    # Against the real VSTO targets, when this machine has them: every attribute the targets pass each
    # writing task must be declared by its stand-in, or MSBuild refuses the call. -CompareInstalledTargets
    # makes the same comparison, and fails where this skips.
    $installedTargets = @(Find-InstalledVstoTargets)
    if ($installedTargets.Count -gt 0) {
        foreach ($r in @(Compare-StandInsWithTargets -TargetsText (Get-Content -LiteralPath $installedTargets[0] -Raw))) {
            Assert-SelfTestEqual $r.What $r.Expected $r.Actual
        }
        Write-Host "       (read: $($installedTargets[0]))"
    }
    else {
        Write-Host '  SKIP the installed-targets comparison: no Visual Studio with the Office workload here.'
    }

    Write-Host ''
    Write-Host '== D7 (c): the comparison itself, on synthetic targets - runs everywhere =='
    $synthetic = @'
<Project xmlns="http://schemas.microsoft.com/developer/msbuild/2003">
  <PropertyGroup><PrepareForRunDependsOn>CopyFilesToOutputDirectory;VisualStudioForApplicationsBuild;RegisterOfficeAddin;</PrepareForRunDependsOn></PropertyGroup>
  <Target Name="RegisterOfficeAddin"><SetOffice2007AddInRegistration Url="u" AddInName="n" Condition="c" /></Target>
  <Target Name="T"><SetInclusionListEntry DeploymentManifestFullPath="d" CertificateThumbprint="t" /><RegisterFormRegions AddInName="n" AssemblyName="a" OfficeApplication="o" /></Target>
</Project>
'@
    $r = @(Compare-StandInsWithTargets -TargetsText $synthetic)
    Assert-SelfTestEqual 'targets the stand-ins cover pass every assertion' 0 @($r | Where-Object { [string]$_.Expected -cne [string]$_.Actual }).Count
    Assert-SelfTestEqual 'one assertion pair per stand-in, and two about the chain' 8 $r.Count
    $r = @(Compare-StandInsWithTargets -TargetsText $synthetic.Replace('CertificateThumbprint="t"', 'CertificateThumbprint="t" NewWriterSwitch="x"'))
    Assert-SelfTestEqual 'a parameter the stand-in lacks is named' 'NewWriterSwitch' (@($r | Where-Object { $_.What -eq 'SetInclusionListEntry - the installed targets pass nothing the stand-in lacks' })[0].Actual)
    $r = @(Compare-StandInsWithTargets -TargetsText $synthetic.Replace('RegisterOfficeAddin;', ''))
    Assert-SelfTestEqual 'a chain that lost RegisterOfficeAddin; fails' 'False' ([string](@($r | Where-Object { $_.What -eq 'the installed targets still put RegisterOfficeAddin on PrepareForRun' })[0].Actual))
    $r = @(Compare-StandInsWithTargets -TargetsText $synthetic.Replace('<RegisterFormRegions AddInName="n" AssemblyName="a" OfficeApplication="o" />', ''))
    Assert-SelfTestEqual 'a writer the targets stopped calling fails' 'False' ([string](@($r | Where-Object { $_.What -eq 'RegisterFormRegions - the installed targets do call it' })[0].Actual))

    Write-Host ''
    Write-Host '== the MSBuild command line =='
    $args1 = Get-MSBuildArgumentList -ProjectPath 'C:\b\source\OutlookAI.csproj' -Thumbprint 'ABCDEF' -StandInTargets 'C:\b\NoHostWrite.targets' -ApplicationVersion '99.99.99.0' -FileLog 'C:\b\msbuild.log'
    $joined = $args1 -join ' '
    Assert-SelfTestEqual 'publishes, like every release' $true ($args1 -contains '/t:Publish')
    Assert-SelfTestEqual 'semicolons in DefineConstants are escaped' $true ($args1 -contains '/p:DefineConstants=VSTO40%3BTRACE')
    Assert-SelfTestEqual 'the chain is ONE quoted global property with a REAL semicolon' $true ($args1 -contains '/p:PrepareForRunDependsOn="CopyFilesToOutputDirectory;VisualStudioForApplicationsBuild"')
    Assert-SelfTestEqual 'and never the %3B spelling, which names one bogus target' $false ($joined.Contains('CopyFilesToOutputDirectory%3B'))
    Assert-SelfTestEqual 'the detailed log is asked for' $true ($joined.Contains('Verbosity=detailed'))
    Assert-SelfTestEqual 'the stand-ins are imported' $true ($args1 -contains '/p:CustomBeforeMicrosoftCommonTargets=C:\b\NoHostWrite.targets')
    Assert-SelfTestEqual 'the throwaway key signs' $true ($args1 -contains '/p:ManifestCertificateThumbprint=ABCDEF')
    Assert-SelfTestEqual 'the IDE''s registering behaviour is pinned off, as in the dev build' $true ($args1 -contains '/p:BuildingInsideVisualStudio=false')
    Assert-SelfTestEqual 'no compiler server' $true ($args1 -contains '/p:UseSharedCompilation=false')
    Assert-SelfTestEqual 'no reused nodes' $true ($args1 -contains '/nodeReuse:false')
    Assert-SelfTestEqual 'nothing registers by name' $false ($joined.Contains('RegisterOfficeAddin'))
    Assert-SelfTestEqual 'the build restores OutlookAI.Core''s packages first (Q167)' $true ($args1 -contains '/restore')
    Assert-SelfTestEqual 'a testbed build sets no Version property - Core keeps the developer version' 0 @($args1 | Where-Object { $_.StartsWith('/p:Version=') }).Count
    $argsRelease = Get-MSBuildArgumentList -ProjectPath 'C:\b\source\OutlookAI.csproj' -Thumbprint 'ABCDEF' -StandInTargets 'C:\b\NoHostWrite.targets' -ApplicationVersion '3.1.1.900' -FileLog 'C:\b\msbuild.log' -AssemblyVersion '3.1.1.900'
    Assert-SelfTestEqual 'a release build carries its version into Core''s build' $true ($argsRelease -contains '/p:Version=3.1.1.900')
    $evalArgs1 = @(Get-MSBuildEvaluationArgumentList -BuildArguments $args1)
    Assert-SelfTestEqual 'guard 1''s evaluation runs no target' 0 @($evalArgs1 | Where-Object { $_.StartsWith('/t:') }).Count
    Assert-SelfTestEqual 'and restores nothing' $false ($evalArgs1 -contains '/restore')
    Assert-SelfTestEqual 'and writes no file log' 0 @($evalArgs1 | Where-Object { $_.StartsWith('/flp:') }).Count
    Assert-SelfTestEqual 'it asks for the chain' '-getProperty:PrepareForRunDependsOn' $evalArgs1[$evalArgs1.Count - 1]
    Assert-SelfTestEqual 'with the build''s own global properties' $true (($evalArgs1 -contains '/p:PrepareForRunDependsOn="CopyFilesToOutputDirectory;VisualStudioForApplicationsBuild"') -and ($evalArgs1 -contains '/p:CustomBeforeMicrosoftCommonTargets=C:\b\NoHostWrite.targets'))
    $args2 = Get-MSBuildArgumentList -ProjectPath 'C:\a b\OutlookAI.csproj' -Thumbprint 'AB' -StandInTargets 'C:\a b\t.targets' -ApplicationVersion '1.2.3.4' -FileLog 'C:\a b\l.log'
    Assert-SelfTestEqual 'a project path with a space is quoted' '"C:\a b\OutlookAI.csproj"' $args2[0]
    Assert-SelfTestEqual 'a property value with a space is quoted' $true ($args2 -contains '/p:CustomBeforeMicrosoftCommonTargets="C:\a b\t.targets"')
    Assert-SelfTestEqual 'a file log path with a space is quoted whole' $true ($args2 -contains '/flp:"LogFile=C:\a b\l.log;Verbosity=detailed;Encoding=UTF-8"')

    Write-Host ''
    Write-Host '== guard 1 proof: MSBuild''s own evaluation =='
    Assert-SelfTestEqual 'the evaluated chain is accepted' 0 (Test-EvaluatedPrepareForRun "`r`n      CopyFilesToOutputDirectory;VisualStudioForApplicationsBuild`r`n").Count
    Assert-SelfTestEqual 'a chain still carrying RegisterOfficeAddin is refused' $true ((Test-EvaluatedPrepareForRun 'CopyFilesToOutputDirectory;VisualStudioForApplicationsBuild;RegisterOfficeAddin;') -join ' ').Contains('guard 1 did not take')
    Assert-SelfTestEqual 'an empty evaluation is refused' 2 (Test-EvaluatedPrepareForRun '').Count

    Write-Host ''
    Write-Host '== guards 1 and 2, proven from the build log =='
    $vsfab = 'Done building target "VisualStudioForApplicationsBuild" in project "OutlookAI.csproj".'
    $good = "a`r`n$StandInSentinel`: SetInclusionListEntry did not run on the build host; nothing was written.`r`n$StandInSentinel`: RegisterFormRegions did not run on the build host; nothing was written.`r`n$vsfab"
    $v = Test-StandInSentinels -LogText $good
    Assert-SelfTestEqual 'both scheduled stand-ins logged and the manifests were made: accepted' $true $v.Ok
    Assert-SelfTestEqual 'and nothing to note' 0 $v.Notes.Count
    $v = Test-StandInSentinels -LogText $vsfab
    Assert-SelfTestEqual 'a log with no stand-in lines is refused' $false $v.Ok
    Assert-SelfTestEqual 'naming both scheduled tasks' 2 $v.Problems.Count
    $v = Test-StandInSentinels -LogText ($good.Replace($vsfab, ''))
    Assert-SelfTestEqual 'a build that never made the manifests is refused' $true (($v.Problems -join ' ').Contains('never finished'))
    $v = Test-StandInSentinels -LogText ($good + "`r`nTarget ""RegisterOfficeAddin"" in file ""x.targets"":")
    Assert-SelfTestEqual 'the registration TARGET appearing is refused' $true (($v.Problems -join ' ').Contains('guard 1 did not hold'))
    $v = Test-StandInSentinels -LogText ($good + "`r`n$StandInSentinel`: SetOffice2007AddInRegistration did not run on the build host; nothing was written.")
    Assert-SelfTestEqual 'the registration stand-in running is accepted' $true $v.Ok
    Assert-SelfTestEqual 'but noted as guard 1 failing' 1 $v.Notes.Count

    Write-Host ''
    Write-Host '== form regions =='
    Assert-SelfTestEqual 'the designer boilerplate is not a form region' 0 (Find-FormRegionDeclarations -SourceTexts @('internal sealed partial class ThisFormRegionCollection : Microsoft.Office.Tools.Outlook.FormRegionCollectionBase')).Count
    Assert-SelfTestEqual 'a declared form region is found' '[FormRegionMessageClass' ((Find-FormRegionDeclarations -SourceTexts @('[FormRegionMessageClass("IPM.Note")]')) -join ',')

    Write-Host ''
    Write-Host '== the signing key, as the VSTO trust store holds it =='
    $manifest = '<asmv1:assembly xmlns:asmv1="urn:schemas-microsoft-com:asm.v1"><Signature xmlns="http://www.w3.org/2000/09/xmldsig#"><KeyInfo><KeyValue><RSAKeyValue><Modulus>AAEC
AwQ=</Modulus><Exponent>AQAB</Exponent></RSAKeyValue></KeyValue></KeyInfo></Signature><x><RSAKeyValue xmlns="http://www.w3.org/2000/09/xmldsig#"><Modulus>AAECAwQ=</Modulus><Exponent>AQAB</Exponent></RSAKeyValue></x></asmv1:assembly>'
    Assert-SelfTestEqual 'namespace and line breaks do not matter' '<RSAKeyValue><Modulus>AAECAwQ=</Modulus><Exponent>AQAB</Exponent></RSAKeyValue>' (Get-ManifestSigningKeyXml -ManifestXml $manifest)
    $twoKeys = $manifest.Replace('<x><RSAKeyValue xmlns="http://www.w3.org/2000/09/xmldsig#"><Modulus>AAECAwQ=', '<x><RSAKeyValue xmlns="http://www.w3.org/2000/09/xmldsig#"><Modulus>BBBBBBB=')
    $threw = $false
    try { $null = Get-ManifestSigningKeyXml -ManifestXml $twoKeys } catch { $threw = $true }
    Assert-SelfTestEqual 'a manifest signed by two keys is refused' $true $threw
    $threw = $false
    try { $null = Get-ManifestSigningKeyXml -ManifestXml '<a/>' } catch { $threw = $true }
    Assert-SelfTestEqual 'an unsigned manifest is refused' $true $threw

    Write-Host ''
    Write-Host '== guard 3: the host snapshot =='
    $before = @('HKCU\Software\Microsoft\Office\Outlook\Addins\OutlookAI|Manifest=String:file:///C:/Source/SixFive7/OutlookAI/bin/Release/OutlookAI.vsto|vstolocal', 'CERT\My\AAAA')
    $same = Compare-HostSnapshot -Before $before -After $before
    Assert-SelfTestEqual 'an unchanged host is the same' $true $same.Same
    $after = @('HKCU\Software\Microsoft\Office\Outlook\Addins\OutlookAI|Manifest=String:file:///C:/w/.work/testbed-addin-payload/source/bin/Release/OutlookAI.vsto|vstolocal', 'CERT\My\AAAA')
    $diff = Compare-HostSnapshot -Before $before -After $after
    Assert-SelfTestEqual 'a repointed registration is a difference' $false $diff.Same
    Assert-SelfTestEqual 'with one line added' 1 $diff.Added.Count
    Assert-SelfTestEqual 'and one removed' 1 $diff.Removed.Count
    $reg = Select-KeyLines -Lines $after -KeyPath 'Software\Microsoft\Office\Outlook\Addins\OutlookAI'
    Assert-SelfTestEqual 'the registration key is selected on its own' 1 $reg.Count
    Assert-SelfTestEqual 'a sibling add-in is not selected' 0 (Select-KeyLines -Lines @('HKCU\Software\Microsoft\Office\Outlook\Addins\OutlookAIX|Manifest=String:x') -KeyPath 'Software\Microsoft\Office\Outlook\Addins\OutlookAI').Count
    $fp = Find-BuildFootprint -Lines $after -BuildDirectory 'C:\w\.work\testbed-addin-payload' -Thumbprint 'FFFF' -ModulusBase64 ''
    Assert-SelfTestEqual 'the build directory is found in forward-slash form' 1 $fp.Count
    $fp = Find-BuildFootprint -Lines @('CERT\TrustedPublisher\ABCDEF0123') -BuildDirectory 'C:\nowhere' -Thumbprint 'abcdef0123' -ModulusBase64 ''
    Assert-SelfTestEqual 'the throwaway thumbprint is found, any case' 1 $fp.Count
    $fp = Find-BuildFootprint -Lines @('HKCU\Software\Microsoft\VSTO\Security\Inclusion\{g}|PublicKey=String:<RSAKeyValue><Modulus>xPrBMfdqBmy/OOrjKDK+dHjJIpIm85CujHMgp6EKe9PSDSKL</Modulus>') -BuildDirectory '' -Thumbprint '' -ModulusBase64 'xPrBMfdqBmy/OOrjKDK+dHjJIpIm85CujHMgp6EKe9PSDSKLzZrFlPsG'
    Assert-SelfTestEqual 'the throwaway public key is found in a trust entry' 1 $fp.Count
    Assert-SelfTestEqual 'the maintainer own entries are not a footprint' 0 (Find-BuildFootprint -Lines $before -BuildDirectory 'C:\w\.work\testbed-addin-payload' -Thumbprint 'FFFF' -ModulusBase64 'ZZZZ').Count

    Write-Host ''
    Write-Host '== the payload manifest =='
    $okManifest = [pscustomobject]@{
        commit      = ('a' * 40)
        version     = '99.99.99.0'
        installer   = [pscustomobject]@{ file = 'OutlookAI-v99.99.99.0.exe'; sha256 = ('A' * 64) }
        addin       = [pscustomobject]@{ 'OutlookAI.dll' = ('B' * 64); 'OutlookAI.vsto' = ('C' * 64); 'OutlookAI.dll.manifest' = ('D' * 64) }
        signing     = [pscustomobject]@{ publicKeyXml = '<RSAKeyValue><Modulus>AA==</Modulus><Exponent>AQAB</Exponent></RSAKeyValue>' }
        vstoRuntime = [pscustomobject]@{ sha256 = $VstoRuntimeSha256 }
        contract    = [pscustomobject]@{ 'McpServer/OutlookAI.Core/AddIn/AddInServerContract.cs' = ('E' * 64); 'McpServer/OutlookAI.Core/AddIn/OfficeSettingKeys.cs' = ('F' * 64) }
    }
    Assert-SelfTestEqual 'a complete manifest has no problems' 0 (Test-PayloadManifestShape $okManifest $VstoRuntimeSha256 $ContractFiles).Count
    $bad = $okManifest.PSObject.Copy()
    $bad.commit = 'HEAD'
    Assert-SelfTestEqual 'a symbolic ref is not a commit' $true ((Test-PayloadManifestShape $bad $VstoRuntimeSha256 $ContractFiles) -join ' ').Contains('commit:')
    $bad = $okManifest.PSObject.Copy()
    $bad.contract = [pscustomobject]@{ 'McpServer/OutlookAI.Core/AddIn/AddInServerContract.cs' = ('E' * 64) }
    Assert-SelfTestEqual 'a manifest without every contract hash is refused' $true ((Test-PayloadManifestShape $bad $VstoRuntimeSha256 $ContractFiles) -join ' ').Contains('contract.McpServer/OutlookAI.Core/AddIn/OfficeSettingKeys.cs')

    Write-Host ''
    Write-Host '== the release build (-ReleaseSigningThumbprint) =='
    $info = "using System.Reflection;`r`n[assembly: AssemblyVersion(""99.99.99.0"")]`r`n[assembly: AssemblyFileVersion(""99.99.99.0"")]`r`n"
    $stampedInfo = Set-AssemblyInfoVersion -Text $info -Version '3.1.1.900'
    Assert-SelfTestEqual 'AssemblyVersion is stamped' $true ($stampedInfo.Contains('AssemblyVersion("3.1.1.900")'))
    Assert-SelfTestEqual 'AssemblyFileVersion is stamped' $true ($stampedInfo.Contains('AssemblyFileVersion("3.1.1.900")'))
    Assert-SelfTestEqual 'and nothing else changes' $info.Replace('99.99.99.0', '3.1.1.900') $stampedInfo
    Assert-SelfTestEqual 'a source without AssemblyFileVersion is refused' $true ($null -eq (Set-AssemblyInfoVersion -Text 'AssemblyVersion("1.0.0.0")' -Version '3.1.1.900'))
    Assert-SelfTestEqual 'a source without AssemblyVersion is refused' $true ($null -eq (Set-AssemblyInfoVersion -Text 'AssemblyFileVersion("1.0.0.0")' -Version '3.1.1.900'))
    Assert-SelfTestEqual 'a 40-character thumbprint is accepted' $true (Test-ThumbprintText '2578F7B869383572E751DD6B61B5374C55C6E995')
    Assert-SelfTestEqual 'a short one is refused' $false (Test-ThumbprintText '2578F7B869383572E751DD6B61B5374C55C6E99')
    Assert-SelfTestEqual 'a non-hex one is refused' $false (Test-ThumbprintText '2578F7B869383572E751DD6B61B5374C55C6E99Z')
    $releaseKey = @('CERT\My\2578F7B869383572E751DD6B61B5374C55C6E995|CN=OutlookAI', 'CERT\TrustedPublisher\2578F7B869383572E751DD6B61B5374C55C6E995|CN=OutlookAI')
    Assert-SelfTestEqual 'the release key, there before and after, is no trace' 0 (Find-HostTraces -Before $releaseKey -After $releaseKey -BuildDirectory 'C:\w\.work\release' -Thumbprint '2578F7B869383572E751DD6B61B5374C55C6E995' -KeyExistedBefore).Count
    Assert-SelfTestEqual 'but the same lines ARE a trace of a throwaway key' 2 (Find-HostTraces -Before $releaseKey -After $releaseKey -BuildDirectory 'C:\w\.work\release' -Thumbprint '2578F7B869383572E751DD6B61B5374C55C6E995').Count
    $newTrust = 'HKCU\Software\Microsoft\VSTO\Security\Inclusion\{g}|Thumbprint=String:2578f7b869383572e751dd6b61b5374c55c6e995'
    Assert-SelfTestEqual 'a line the build added naming the release key is a trace' 1 (Find-HostTraces -Before $releaseKey -After ($releaseKey + $newTrust) -BuildDirectory 'C:\w\.work\release' -Thumbprint '2578F7B869383572E751DD6B61B5374C55C6E995' -KeyExistedBefore).Count
    $oldDirTrace = 'HKCU\Software\Microsoft\VSTO\Security\Inclusion\{h}|Url=String:file:///C:/w/.work/release/source/publish/OutlookAI.vsto'
    Assert-SelfTestEqual 'the build directory is a trace even on a line that was already there' 1 (Find-HostTraces -Before @($oldDirTrace) -After @($oldDirTrace) -BuildDirectory 'C:\w\.work\release' -Thumbprint 'FFFF' -KeyExistedBefore).Count
    $publishArgs = Get-ServerPublishArgumentList -ProjectPath 'C:\b\source\McpServer\OutlookAI.McpServer\OutlookAI.McpServer.csproj' -Version '3.1.1.900' -OutputDir 'C:\b\source\publish\McpServer'
    Assert-SelfTestEqual 'the server is published, Release, win-x64' 'publish|-c Release|-r win-x64' ('{0}|{1} {2}|{3} {4}' -f $publishArgs[0], $publishArgs[2], $publishArgs[3], $publishArgs[4], $publishArgs[5])
    Assert-SelfTestEqual 'framework-dependent - self-contained would pass the 50 MB cap' $true (($publishArgs -join ' ').Contains('--self-contained false'))
    Assert-SelfTestEqual 'with the release version' $true ($publishArgs -contains '-p:Version=3.1.1.900')
    Assert-SelfTestEqual 'into publish\McpServer, where Installer.iss picks it up' $true ($publishArgs -contains 'C:\b\source\publish\McpServer')
    Assert-SelfTestEqual 'with no build server left behind' $true ($publishArgs -contains '--disable-build-servers')
    $spaced = Get-ServerPublishArgumentList -ProjectPath 'C:\a b\s.csproj' -Version '1.2.3.4' -OutputDir 'C:\a b\out'
    Assert-SelfTestEqual 'paths with a space are quoted' '"C:\a b\s.csproj"|"C:\a b\out"' ($spaced[1] + '|' + $spaced[10])
    Assert-SelfTestEqual 'the two executables the release must stamp' 'OutlookAI.McpServer.exe,OutlookAI.ComHost.exe' ($ServerExecutables -join ',')
    $setupArgs = Get-RuntimeSetupPublishArgumentList -ProjectPath 'C:\b\source\McpServer\OutlookAI.RuntimeSetup\OutlookAI.RuntimeSetup.csproj' -Version '3.1.1.900' -OutputDir 'C:\b\source\publish\RuntimeSetup'
    Assert-SelfTestEqual 'the runtime helper is published, Release, for .NET Framework 4.8' 'publish|-c Release|-f net48' ('{0}|{1} {2}|{3} {4}' -f $setupArgs[0], $setupArgs[2], $setupArgs[3], $setupArgs[4], $setupArgs[5])
    Assert-SelfTestEqual 'with the release version' $true ($setupArgs -contains '-p:Version=3.1.1.900')
    Assert-SelfTestEqual 'into publish\RuntimeSetup, where Installer.iss runs it from' $true ($setupArgs -contains 'C:\b\source\publish\RuntimeSetup')
    Assert-SelfTestEqual 'with no runtime identifier - a .NET Framework executable has none' $false (($setupArgs -contains '-r') -or (($setupArgs -join ' ').Contains('--self-contained')))
    Assert-SelfTestEqual 'the executable Installer.iss runs' $true ([System.IO.File]::ReadAllText((Join-Path (Split-Path -Parent (Split-Path -Parent $PSScriptRoot)) 'Installer.iss')).Contains("{app}\RuntimeSetup\$RuntimeSetupExecutable"))
    Assert-SelfTestEqual 'the staged RegisterAI that matches the pin is accepted' $true ($null -eq (Get-RegisterAiMediaProblem -Exists $true -Path 'C:\m\RegisterAI.exe' -Sha256 $RegisterAiSha256 -Bytes $RegisterAiBytes))
    $missing = [string](Get-RegisterAiMediaProblem -Exists $false -Path 'C:\m\RegisterAI.exe' -Sha256 '' -Bytes 0)
    Assert-SelfTestEqual 'a RegisterAI that is not staged is refused, saying where it comes from' $true ($missing.Contains('NOT STAGED: C:\m\RegisterAI.exe') -and $missing.Contains($RegisterAiSource))
    Assert-SelfTestEqual 'one with another hash is refused, naming both' $true ([string](Get-RegisterAiMediaProblem -Exists $true -Path 'C:\m\RegisterAI.exe' -Sha256 ('0' * 64) -Bytes $RegisterAiBytes)).Contains($RegisterAiSha256)
    Assert-SelfTestEqual 'and one of another length' $true ([string](Get-RegisterAiMediaProblem -Exists $true -Path 'C:\m\RegisterAI.exe' -Sha256 $RegisterAiSha256 -Bytes 1)).Contains('not the pinned file')
    Assert-SelfTestEqual 'the pin is a SHA-256 and the source names its version' $true (($RegisterAiSha256 -match '^[0-9A-F]{64}$') -and $RegisterAiSource.Contains("/v$RegisterAiVersion/"))

    Write-Host ''
    Write-Host '== the licence notices of the payload (Q218 (a)) =='
    $noticesSample = "notices`n  McpServer\Lib.dll     Lib 1.0     MIT`n  setup.exe     Visual Studio`n"
    Assert-SelfTestEqual 'a bundled file the notices name on a line of its own passes' 0 @(Get-UnnoticedPayloadFiles -RelativePaths @('McpServer\Lib.dll', 'setup.exe') -NoticesText $noticesSample).Count
    Assert-SelfTestEqual 'one they do not name is reported by its place' 'McpServer\Other.dll' (@(Get-UnnoticedPayloadFiles -RelativePaths @('McpServer\Other.dll') -NoticesText $noticesSample) -join ',')
    Assert-SelfTestEqual 'the same file name in another folder is not enough' 'Lib.dll' (@(Get-UnnoticedPayloadFiles -RelativePaths @('Lib.dll') -NoticesText $noticesSample) -join ',')
    Assert-SelfTestEqual 'a name in passing, not on a line of its own, is not enough' 'Mentioned.dll' (@(Get-UnnoticedPayloadFiles -RelativePaths @('Mentioned.dll') -NoticesText 'as Mentioned.dll says') -join ',')
    Assert-SelfTestEqual 'OutlookAI''s own files need no notice' 0 @(Get-UnnoticedPayloadFiles -RelativePaths @('OutlookAI.dll', 'McpServer\OutlookAI.Core.dll', 'RuntimeSetup\OutlookAI.RuntimeSetup.exe') -NoticesText '').Count
    Assert-SelfTestEqual 'nor does a file that is no program' 0 @(Get-UnnoticedPayloadFiles -RelativePaths @('McpServer\appsettings.json', 'OutlookAI.vsto', 'OutlookAI.dll.manifest') -NoticesText '').Count
    $deployNotices = "notices`n  Application Files\OutlookAI_<version>\Lib.dll.deploy     Lib 1.0     MIT`n"
    Assert-SelfTestEqual 'a deployment copy is named in the folder the list calls OutlookAI_<version>' 0 @(Get-UnnoticedPayloadFiles -RelativePaths @('Application Files\OutlookAI_3_1_1_900\Lib.dll.deploy') -NoticesText $deployNotices).Count
    Assert-SelfTestEqual 'one the list does not name is reported in the form the list would give it' 'Application Files\OutlookAI_<version>\Other.dll.deploy' (@(Get-UnnoticedPayloadFiles -RelativePaths @('Application Files\OutlookAI_3_1_1_900\Other.dll.deploy') -NoticesText $deployNotices) -join ',')
    Assert-SelfTestEqual 'the file itself does not cover its deployment copy' 'Application Files\OutlookAI_<version>\Lib.dll.deploy' (@(Get-UnnoticedPayloadFiles -RelativePaths @('Application Files\OutlookAI_3_1_1_900\Lib.dll.deploy') -NoticesText "notices`n  Lib.dll     Lib 1.0     MIT`n") -join ',')
    Assert-SelfTestEqual 'OutlookAI''s own deployment copies need no notice' 0 @(Get-UnnoticedPayloadFiles -RelativePaths @('Application Files\OutlookAI_3_1_1_900\OutlookAI.dll.deploy', 'Application Files\OutlookAI_3_1_1_900\OutlookAI.Core.dll.deploy') -NoticesText '').Count
    $realNotices = [System.IO.File]::ReadAllText((Join-Path (Split-Path -Parent (Split-Path -Parent $PSScriptRoot)) 'THIRD-PARTY-NOTICES.txt'))
    Assert-SelfTestEqual 'the repository''s notices name the files every add-in payload carries' 0 @(Get-UnnoticedPayloadFiles -RelativePaths @('setup.exe', 'System.Reflection.DispatchProxy.dll', 'Microsoft.Office.Tools.Common.v4.0.Utilities.dll', 'Microsoft.Office.Tools.Outlook.v4.0.Utilities.dll', 'Application Files\OutlookAI_3_1_1_900\System.Reflection.DispatchProxy.dll.deploy', 'Application Files\OutlookAI_3_1_1_900\Microsoft.Office.Tools.Common.v4.0.Utilities.dll.deploy', 'Application Files\OutlookAI_3_1_1_900\Microsoft.Office.Tools.Outlook.v4.0.Utilities.dll.deploy') -NoticesText $realNotices).Count
    Assert-SelfTestEqual 'and RegisterAI at the release this script pins, in the list and in the text under it' 'True|True' ('{0}|{1}' -f [regex]::IsMatch($realNotices, ('(?m)^  RegisterAI\\RegisterAI\.exe +RegisterAI ' + [regex]::Escape($RegisterAiVersion) + ' ')), $realNotices.Contains("release $RegisterAiVersion of"))
    Assert-SelfTestEqual 'an installer that puts the notices in OutlookAI''s folder is held to them' $true (Test-InstallerCarriesNotices -InstallerText "[Files]`nSource: `"THIRD-PARTY-NOTICES.txt`"; DestDir: `"{app}`"; Flags: ignoreversion`n")
    Assert-SelfTestEqual 'one from before Q218 (a), which does not, is not' $false (Test-InstallerCarriesNotices -InstallerText "[Files]`nSource: `"publish\*`"; DestDir: `"{app}`"`n")
    Assert-SelfTestEqual 'nor is one whose line for them is commented out' $false (Test-InstallerCarriesNotices -InstallerText "[Files]`n; Source: `"THIRD-PARTY-NOTICES.txt`"; DestDir: `"{app}`"`n")
    Assert-SelfTestEqual 'the repository''s Installer.iss puts them there' $true (Test-InstallerCarriesNotices -InstallerText ([System.IO.File]::ReadAllText((Join-Path (Split-Path -Parent (Split-Path -Parent $PSScriptRoot)) 'Installer.iss'))))

    Write-Host ''
    Write-Host '== the packages'' own notices, copied as they ship (Q218 (a)) =='
    Assert-SelfTestEqual 'a package''s THIRD-PARTY-NOTICES.TXT is its notice file, in any case' 'True|True|True' ('{0}|{1}|{2}' -f (Test-PackageNoticeFileName 'THIRD-PARTY-NOTICES.TXT'), (Test-PackageNoticeFileName 'ThirdPartyNotices.txt'), (Test-PackageNoticeFileName 'third-party-notices.md'))
    Assert-SelfTestEqual 'its licence is not, nor a name that only starts so' 'False|False' ('{0}|{1}' -f (Test-PackageNoticeFileName 'LICENSE.TXT'), (Test-PackageNoticeFileName 'THIRD-PARTY-NOTICES.TXT.bak'))
    Assert-SelfTestEqual 'a package built from a GitHub tree is named after the tree and its commit' 'dotnet-dotnet-297acf9.txt' (Get-NoticeCopyName -PackageId 'Microsoft.Extensions.Hosting' -Version '11.0.0' -RepositoryUrl 'https://github.com/dotnet/dotnet' -Commit '297acf930fb0f5c07fd4e51d78e521b4ad2e5d1f')
    Assert-SelfTestEqual 'a .git ending and a capital commit change nothing' 'dotnet-runtime-abcdef1.txt' (Get-NoticeCopyName -PackageId 'X' -Version '1.0.0' -RepositoryUrl 'https://github.com/dotnet/runtime.git' -Commit 'ABCDEF1234567')
    Assert-SelfTestEqual 'one that names no tree is named after itself' 'System.Reflection.DispatchProxy-4.7.1.txt' (Get-NoticeCopyName -PackageId 'System.Reflection.DispatchProxy' -Version '4.7.1' -RepositoryUrl '' -Commit '')
    Assert-SelfTestEqual 'and so is one that names a tree but no commit' 'Lib-1.0.0.txt' (Get-NoticeCopyName -PackageId 'Lib' -Version '1.0.0' -RepositoryUrl 'https://github.com/o/lib' -Commit '')
    $recordJson = '{"targets":{"net11.0-windows/win-x64":{"Lib/1.0.0":{"type":"package","runtime":{"lib/net11.0/Lib.dll":{}}},"Native/2.0.0":{"type":"package","runtimeTargets":{"runtimes/win/lib/net11.0/Native.dll":{"assetType":"runtime"}}},"Unused/3.0.0":{"type":"package","runtime":{"lib/net11.0/Unused.dll":{}}},"OutlookAI.Core/1.0.0":{"type":"project","runtime":{"bin/placeholder/OutlookAI.Core.dll":{}}}}},"libraries":{},"packageFolders":{}}'
    $record = $recordJson | ConvertFrom-Json
    Assert-SelfTestEqual 'the packages that provide the payload''s files, from a runtime and a runtime-target asset' 'Lib/1.0.0|Native/2.0.0' ((Get-ProvidingPackages -AssetsRecords @($record) -FileNames @('lib.DLL', 'Native.dll', 'setup.exe')) -join '|')
    Assert-SelfTestEqual 'a project is no package, and a file no package provides gives none' 0 @(Get-ProvidingPackages -AssetsRecords @($record) -FileNames @('OutlookAI.Core.dll', 'Microsoft.Office.Tools.Common.v4.0.Utilities.dll')).Count
    $samePlan = Get-NoticeCopyPlan -Notices @(
        [pscustomobject]@{ Package = 'B 1.0.0'; Source = 'b'; Name = 'o-r-1234567.txt'; Hash = 'H1' },
        [pscustomobject]@{ Package = 'A 1.0.0'; Source = 'a'; Name = 'o-r-1234567.txt'; Hash = 'H1' },
        [pscustomobject]@{ Package = 'C 2.0.0'; Source = 'c'; Name = 'C-2.0.0.txt'; Hash = 'H2' })
    Assert-SelfTestEqual 'one copy of each distinct file, with every package that carries it' 'C-2.0.0.txt:C 2.0.0|o-r-1234567.txt:A 1.0.0,B 1.0.0' (@($samePlan.Copies | ForEach-Object { $_.Name + ':' + ($_.Packages -join ',') }) -join '|')
    Assert-SelfTestEqual 'and no problem' 0 $samePlan.Problems.Count
    $clashPlan = Get-NoticeCopyPlan -Notices @(
        [pscustomobject]@{ Package = 'A 1.0.0'; Source = 'a'; Name = 'o-r-1234567.txt'; Hash = 'H1' },
        [pscustomobject]@{ Package = 'B 1.0.0'; Source = 'b'; Name = 'o-r-1234567.txt'; Hash = 'H9' })
    Assert-SelfTestEqual 'two different files under one name are a problem, not an overwrite' 1 $clashPlan.Problems.Count
    Assert-SelfTestEqual 'nothing to copy gives nothing' 0 (Get-NoticeCopyPlan -Notices @()).Copies.Count
    Assert-SelfTestEqual 'a copied notice the list does not name is reported' 'package-notices\o-r-1234567.txt' (@(Get-UnnoticedPayloadFiles -RelativePaths @('package-notices\o-r-1234567.txt') -NoticesText $noticesSample) -join ',')
    Assert-SelfTestEqual 'one it names passes' 0 @(Get-UnnoticedPayloadFiles -RelativePaths @('package-notices\o-r-1234567.txt') -NoticesText "notices`n  package-notices\o-r-1234567.txt     A 1.0.0`n").Count
    Write-Host ''
    Write-Host '== the notices name the version the installer carries (2026-12-28) =='
    $versionNotices = "notices`n  McpServer\Lib.dll     Lib 1.0.0     MIT`n  McpServer\Lib.Core.dll     Lib.Core 1.0.0     MIT`n  setup.exe     Visual Studio     Microsoft's`n  Application Files\OutlookAI_<version>\Lib.dll.deploy     Lib 1.0.0     MIT`n`nLib and Lib.Core 1.0.0 - MIT`n"
    $carried = [ordered]@{ 'McpServer\Lib.dll' = @('Lib 1.0.0'); 'McpServer\Lib.Core.dll' = @('Lib.Core 1.0.0'); 'setup.exe' = @('Visual Studio'); 'Application Files\OutlookAI_3_1_1_900\Lib.dll.deploy' = @('Lib 1.0.0') }
    Assert-SelfTestEqual 'a list that names each file''s package and version passes' 0 @(Get-WrongNotices -Origins $carried -NoticesText $versionNotices).Count
    $newer = [ordered]@{ 'McpServer\Lib.dll' = @('Lib 1.1.0'); 'Application Files\OutlookAI_3_1_1_900\Lib.dll.deploy' = @('Lib 1.1.0') }
    Assert-SelfTestEqual 'a newer version than the list names stops the build, by the file and both versions' @(
        'McpServer\Lib.dll is from Lib 1.1.0, and the list says Lib 1.0.0',
        'Application Files\OutlookAI_<version>\Lib.dll.deploy is from Lib 1.1.0, and the list says Lib 1.0.0') @(Get-WrongNotices -Origins $newer -NoticesText $versionNotices)
    Assert-SelfTestEqual 'and so does the heading over a licence that names the old one' @(
        'McpServer\Lib.Core.dll is from Lib.Core 1.1.0, and the list says Lib.Core 1.0.0',
        'line 7 names Lib.Core 1.0.0, and the installer carries Lib.Core 1.1.0') @(Get-WrongNotices -Origins ([ordered]@{ 'McpServer\Lib.Core.dll' = @('Lib.Core 1.1.0') }) -NoticesText $versionNotices)
    Assert-SelfTestEqual 'a file that comes from another package now is one too' 'setup.exe is from Lib 1.0.0, and the list says Visual Studio' (@(Get-WrongNotices -Origins ([ordered]@{ 'setup.exe' = @('Lib 1.0.0') }) -NoticesText $versionNotices) -join '|')
    Assert-SelfTestEqual 'where two packages provide the name and neither has the bytes, either passes' 0 @(Get-WrongNotices -Origins ([ordered]@{ 'McpServer\Lib.dll' = @('Lib 0.9.0', 'Lib 1.0.0') }) -NoticesText $versionNotices).Count
    Assert-SelfTestEqual 'a file the list does not name at all is the other check''s' 0 @(Get-WrongNotices -Origins ([ordered]@{ 'McpServer\Other.dll' = @('Other 1.0.0') }) -NoticesText $versionNotices).Count
    Assert-SelfTestEqual 'the repository''s notices name RegisterAI at the pinned version, and refuse it at another' '0|1' ('{0}|{1}' -f @(Get-WrongNotices -Origins ([ordered]@{ 'RegisterAI\RegisterAI.exe' = @("RegisterAI $RegisterAiVersion") }) -NoticesText $realNotices).Count, @(Get-WrongNotices -Origins ([ordered]@{ 'RegisterAI\RegisterAI.exe' = @('RegisterAI 99.0.0') }) -NoticesText $realNotices).Count)

    # Real files, in a scratch directory under %TEMP% that is removed afterwards: these cases are about
    # reading a package folder and its .nuspec.
    $scratch = Join-Path ([System.IO.Path]::GetTempPath()) ('oai-notices-selftest-' + [guid]::NewGuid().ToString('N'))
    try {
        $cache = Join-Path $scratch 'packages'
        foreach ($pkg in @(@('lib', '1.0.0', '<repository type="git" url="https://github.com/o/lib" commit="1234567890abcdef" />', 'notices of Lib'), @('native', '2.0.0', '', 'notices of Native'), @('plain', '3.0.0', '', ''))) {
            $folder = Join-Path $cache (Join-Path $pkg[0] $pkg[1])
            New-Item -ItemType Directory -Force -Path $folder | Out-Null
            [System.IO.File]::WriteAllText((Join-Path $folder ($pkg[0] + '.nuspec')), ('<?xml version="1.0"?><package xmlns="http://schemas.microsoft.com/packaging/2013/05/nuspec.xsd"><metadata><id>{0}</id>{1}</metadata></package>' -f $pkg[0], $pkg[2]))
            if ($pkg[3]) { [System.IO.File]::WriteAllText((Join-Path $folder 'THIRD-PARTY-NOTICES.TXT'), $pkg[3]) }
            [System.IO.File]::WriteAllText((Join-Path $folder 'LICENSE.TXT'), 'licence')
        }
        $diskJson = '{"targets":{"net48":{"Lib/1.0.0":{"type":"package","runtime":{"lib/net48/Lib.dll":{}}},"Native/2.0.0":{"type":"package","runtime":{"lib/net48/Native.dll":{}}},"Plain/3.0.0":{"type":"package","runtime":{"lib/net48/Plain.dll":{}}}}},"libraries":{"Lib/1.0.0":{"type":"package","path":"lib/1.0.0"},"Native/2.0.0":{"type":"package","path":"native/2.0.0"},"Plain/3.0.0":{"type":"package","path":"plain/3.0.0"}},"packageFolders":{"' + $cache.Replace('\', '\\') + '\\":{}}}'
        $found = @(Get-PackageNotices -AssetsRecords @($diskJson | ConvertFrom-Json) -FileNames @('Lib.dll', 'Native.dll', 'Plain.dll'))
        Assert-SelfTestEqual 'the notice files found in the package cache, each named by its tree or its package' 'Lib 1.0.0=o-lib-1234567.txt|Native 2.0.0=Native-2.0.0.txt' (@($found | Sort-Object Package | ForEach-Object { $_.Package + '=' + $_.Name }) -join '|')
        Assert-SelfTestEqual 'each read from its own package folder, with its hash' 'True|True' ('{0}|{1}' -f ($found[0].Source -eq (Join-Path $cache 'lib\1.0.0\THIRD-PARTY-NOTICES.TXT')), ($found[0].Hash -match '^[0-9A-F]{64}$'))
        $thrown = ''
        try { Get-PackageNotices -AssetsRecords @($diskJson.Replace('"path":"plain/3.0.0"', '"path":"gone/3.0.0"') | ConvertFrom-Json) -FileNames @('Plain.dll') | Out-Null } catch { $thrown = $_.Exception.Message }
        Assert-SelfTestEqual 'a package whose folder is gone from the cache stops the build' $true ($thrown.Contains('Plain/3.0.0'))
        # Two versions of one package beside each other, as two projects of one build may restore them.
        $payload = New-Item -ItemType Directory -Force -Path (Join-Path $scratch 'payload')
        foreach ($v in '1.0.0', '1.1.0') {
            $lib = New-Item -ItemType Directory -Force -Path (Join-Path $cache "lib\$v\lib\net48")
            [System.IO.File]::WriteAllText((Join-Path $lib.FullName 'Lib.dll'), "Lib $v")
        }
        foreach ($f in @(@('Lib.dll', 'Lib 1.1.0'), @('Lib.dll.deploy', 'Lib 1.0.0'), @('setup.exe', 'x'))) { [System.IO.File]::WriteAllText((Join-Path $payload.FullName $f[0]), $f[1]) }
        New-Item -ItemType Directory -Force -Path (Join-Path $payload.FullName 'changed') | Out-Null
        [System.IO.File]::WriteAllText((Join-Path $payload.FullName 'changed\Lib.dll'), 'neither')
        $two = $diskJson.Replace('"net48":{', '"net48":{"Lib/1.1.0":{"type":"package","runtime":{"lib/net48/Lib.dll":{}}},').Replace('"libraries":{', '"libraries":{"Lib/1.1.0":{"type":"package","path":"lib/1.1.0"},') | ConvertFrom-Json
        $names = Get-ProvidedFiles -AssetsRecords @($two) -FileNames @('Lib.dll', 'setup.exe')
        $originOf = { param([string] $f) @(Get-PayloadFileOrigins -AssetsRecords @($two) -Provided $names -Path (Join-Path $payload.FullName $f)) -join ' or ' }
        Assert-SelfTestEqual 'a file is of the version whose bytes it has, and so is its deployment copy' 'Lib 1.1.0|Lib 1.0.0' ('{0}|{1}' -f (& $originOf 'Lib.dll'), (& $originOf 'Lib.dll.deploy'))
        Assert-SelfTestEqual 'with the bytes of neither it may be either' 'Lib 1.0.0 or Lib 1.1.0' (& $originOf 'changed\Lib.dll')
        Assert-SelfTestEqual 'and a file no package provides is Visual Studio''s' 'Visual Studio' (& $originOf 'setup.exe')
    }
    finally { if (Test-Path -LiteralPath $scratch) { Remove-Item -LiteralPath $scratch -Recurse -Force } }

    Write-Host ''
    Write-Host '== the output directory =='
    Assert-SelfTestEqual 'under .work is allowed' $false (Test-IsUnderGitWorkTreeButNotWork -Path 'C:\r\.work\testbed-addin-payload' -WorkTreeRoot 'C:\r')
    Assert-SelfTestEqual 'elsewhere in the working tree is refused' $true (Test-IsUnderGitWorkTreeButNotWork -Path 'C:\r\Testbed\out' -WorkTreeRoot 'C:\r')
    Assert-SelfTestEqual 'outside the working tree is allowed' $false (Test-IsUnderGitWorkTreeButNotWork -Path 'D:\payloads' -WorkTreeRoot 'C:\r')
    Assert-SelfTestEqual 'an -OutDir with a comma is refused - MSBuild would split it' $true ([string](Get-MSBuildPathProblem 'C:\w\.work\testbed-addin-payload-A,B')).Contains("contains ','")
    Assert-SelfTestEqual 'and one with a semicolon' $true ([string](Get-MSBuildPathProblem 'C:\w\.work\a;b')).Contains("contains ';'")
    Assert-SelfTestEqual 'a path with both is refused naming both' $true ([string](Get-MSBuildPathProblem 'C:\a,b;c')).Contains("',' and ';'")
    Assert-SelfTestEqual 'a space is accepted - Format-MSBuildProperty quotes it' '' ([string](Get-MSBuildPathProblem 'C:\a b\.work\testbed-addin-payload'))

    Write-Host '== the toolchain refusal belongs to the VSTO check (this file''s own syntax tree) =='
    # Lines put between `if ($vstoTargets.Count -gt 0)` and its else would bind the refusal to another
    # if, and then refuse a machine that has the targets and let through one that has none.
    $ownAst = [System.Management.Automation.Language.Parser]::ParseFile($PSCommandPath, [ref]$null, [ref]$null)
    $refusalIfs = @($ownAst.FindAll({
                param($n)
                $n -is [System.Management.Automation.Language.IfStatementAst] -and $null -ne $n.ElseClause -and
                $n.ElseClause.Extent.Text.Contains('vswhere found no VSTO build targets')
            }, $true))
    Assert-SelfTestEqual 'one if statement carries the no-VSTO-targets refusal in its else' 1 $refusalIfs.Count
    $refusalCondition = ''
    if ($refusalIfs.Count -eq 1) { $refusalCondition = $refusalIfs[0].Clauses[0].Item1.Extent.Text }
    Assert-SelfTestEqual 'and its condition is the VSTO targets count, not the release switch' '$vstoTargets.Count -gt 0' $refusalCondition

    Write-Host ''
    Write-Host ''
    Write-Host 'NOT COVERED HERE. Only a real build, and then a guest, can settle these:'
    Write-Host '  * that MSBuild on this machine honours Override="true" and the stand-ins actually run'
    Write-Host '  * that the host snapshot really is unchanged after a build'
    Write-Host '  * that SignFile accepts the throwaway certificate, and that it is gone afterwards'
    Write-Host '  * that the release key signs, and that the MCP server publishes with the release version'
    Write-Host '    - which Tools/Publish-Release.ps1''s dry run shows'
    Write-Host '  * that the installer this produces installs silently and the add-in LOADS on a guest'
    Write-Host '    - which is Testbed/guest/Install-OutlookAIAddIn.ps1''s job, not this script''s'

    return (Complete-SelfTest)
}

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

It is RegisterAI $RegisterAiVersion, the maintainer's own registrar, which setup, the add-in and OutlookAI
Settings run to keep the mail server registered in the AI apps on the PC (Q246). No build downloads it:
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
    throw 'REFUSING TO BUILD THE RELEASE: dotnet.exe was not found (PATH, Program Files\dotnet). The release publishes the MCP server with the .NET 11 SDK.'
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
if ($SelfTest) { exit (Invoke-SelfTest) }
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
$OutDir = [System.IO.Path]::GetFullPath($OutDir)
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
    Say '== Media: RegisterAI (Q246) =='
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

    # A release stamps its version into OutlookAI.Core.dll as well.
    $coreVersion = $null
    if ($Release) { $coreVersion = $Version }
    $msbuildArgs = Get-MSBuildArgumentList -ProjectPath $project -Thumbprint $thumb -StandInTargets $standInPath `
        -ApplicationVersion $Version -FileLog $msbuildLog -AssemblyVersion $coreVersion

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
    Say '== Build (the release''s "Build and Publish", with guards 1 and 2) =='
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
            foreach ($required in @('OutlookAI.vsto', 'OutlookAI.dll.manifest', 'OutlookAI.dll')) {
                if (-not (Test-Path -LiteralPath (Join-Path $publish $required))) { $buildProblems += "Missing after flatten: publish\$required" }
            }
            # The assembly beside the manifest is the one the registration loads, so with any version but
            # the release's the add-in does not load.
            if ($Release -and (Test-Path -LiteralPath (Join-Path $publish 'OutlookAI.dll'))) {
                $dllVersion = (Get-Item -LiteralPath (Join-Path $publish 'OutlookAI.dll')).VersionInfo.FileVersion
                if ($dllVersion -ne $Version) { $buildProblems += "The flattened OutlookAI.dll is $dllVersion, not $Version." }
                else { Say "  publish\OutlookAI.dll carries $dllVersion" }
            }
            # And the Core beside it, where the commit has one.
            if ($Release -and (Test-Path -LiteralPath (Join-Path $publish 'OutlookAI.Core.dll'))) {
                $coreDllVersion = (Get-Item -LiteralPath (Join-Path $publish 'OutlookAI.Core.dll')).VersionInfo.FileVersion
                if ($coreDllVersion -ne $Version) { $buildProblems += "The flattened OutlookAI.Core.dll is $coreDllVersion, not $Version - the release's Version did not reach Core's build." }
                else { Say "  publish\OutlookAI.Core.dll carries $coreDllVersion" }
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
    Say '       it, so the likeliest writer is the maintainer''s own Outlook; read it anyway:'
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
    Say '== MCP server (the release''s "Publish MCP server", into the same tree) =='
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
Say '== Licence notices: every program file of another maker is named in THIRD-PARTY-NOTICES.txt (Q218 (a)) =='
$noticesPath = Join-Path $sourceDir 'THIRD-PARTY-NOTICES.txt'
$carriesNotices = (Test-InstallerCarriesNotices -InstallerText ([System.IO.File]::ReadAllText((Join-Path $sourceDir 'Installer.iss')))) -and (Test-Path -LiteralPath $noticesPath)
if (-not $carriesNotices) {
    if ($Release) { throw "REFUSING TO BUILD: the installer of $commit does not put THIRD-PARTY-NOTICES.txt in OutlookAI's folder, and a release carries it (Q218 (a))." }
    Say "  SKIPPED: the installer of $commit does not carry THIRD-PARTY-NOTICES.txt - a commit from before Q218 (a)"
}
else {
    $publishRoot = Join-Path $sourceDir 'publish'
    # The packages' own notices: each distinct one, byte for byte, from the package folders this build
    # restored from, found through the restore records the builds above left.
    $assetsRecords = @(Get-ChildItem -LiteralPath $sourceDir -Recurse -File -Filter 'project.assets.json' |
        Where-Object { -not $_.FullName.StartsWith($publishRoot + '\', [System.StringComparison]::OrdinalIgnoreCase) } |
        ForEach-Object { [System.IO.File]::ReadAllText($_.FullName) | ConvertFrom-Json })
    $programNames = @(Get-ChildItem -LiteralPath $publishRoot -Recurse -File | Where-Object { Test-ForeignProgramFile -RelativePath $_.Name } |
        ForEach-Object { $_.Name -replace '\.deploy$', '' } | Sort-Object -Unique)
    $plan = Get-NoticeCopyPlan -Notices @(Get-PackageNotices -AssetsRecords $assetsRecords -FileNames $programNames)
    if ($plan.Problems.Count -gt 0) { throw ('REFUSING TO BUILD: ' + ($plan.Problems -join '; ') + ' (Q218 (a)).') }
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
        throw ("REFUSING TO BUILD: the installer would carry {0} file(s) of other makers that THIRD-PARTY-NOTICES.txt does not name: {1}. Add each by its place in OutlookAI's folder - a program file with its package's licence reproduced in full, a package's own notice with the packages that carry it (Q218 (a))." -f $unnoticed.Count, ($unnoticed -join ', '))
    }
    $foreign = @($payloadFiles | Where-Object { Test-ForeignProgramFile -RelativePath $_ })
    $origins = [ordered]@{}
    $provided = Get-ProvidedFiles -AssetsRecords $assetsRecords -FileNames $programNames
    foreach ($f in $foreign) { $origins[$f] = @(Get-PayloadFileOrigins -AssetsRecords $assetsRecords -Provided $provided -Path (Join-Path $publishRoot $f)) }
    $registerAiPlace = "$RegisterAiPublishFolder\$RegisterAiFileName"
    if ($origins.Contains($registerAiPlace)) { $origins[$registerAiPlace] = @("RegisterAI $RegisterAiVersion") }
    $wrong = @(Get-WrongNotices -Origins $origins -NoticesText ([System.IO.File]::ReadAllText($noticesPath)))
    if ($wrong.Count -gt 0) {
        throw ('REFUSING TO BUILD: THIRD-PARTY-NOTICES.txt names another version or source than the installer carries, in {0} place(s): {1}. Correct each, and look whether the licence reproduced there is still that version''s (Q218 (a)).' -f $wrong.Count, ($wrong -join '; '))
    }
    Say "  OK  $($foreign.Count) program file(s) of other makers and $(@($plan.Copies).Count) package notice(s), every one named there, each file with the version it is"
}

# ---------------------------------------------------------------------------------------------
Say ''
Say '== Installer (the release''s "Create installer", from the same tree) =='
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
        subject          = 'CN=OutlookAI Testbed'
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
    hostUntouched = [ordered]@{
        linesCompared = @($after).Count
        footprints    = 0
        registrationUnchanged = $true
    }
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
Say 'BOTH GUESTS need it: Phase7LiveMcpToolShapeTests.Health_OverStdio_... declares only Requires=AddInRegistry,'
Say 'so it runs - and fails without the add-in - on the unindexed guest as well as the indexed one.'
