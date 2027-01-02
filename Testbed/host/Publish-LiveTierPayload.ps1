# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    Stages on the host what a guest needs before `dotnet test` can run there: the suite's source, and
    every NuGet package it uses as an offline folder feed. Also checks the staged .NET SDK installer.

.DESCRIPTION
    A test guest has no network, so a restore there that reaches for nuget.org fails. What it needs is
    made here and copied in:

      Source.zip   -> C:\OutlookAI-Q5\src              the repository at a commit. The guest builds the
                                                       suite itself.
      NuGet.zip    -> C:\OutlookAI-Q5\nuget-offline    every .nupkg the suite's restore names, as a
                                                       folder feed.
      the SDK      -> C:\OutlookAI-Q5\media\           not made here. Testbed/host/Get-TestbedMedia.ps1
                                                       fetches the installer; this script holds it to
                                                       the hash in Testbed/media/media.json and prints
                                                       that hash, which Testbed/guest/Install-DotnetSdk.ps1
                                                       asks for.

    The source is a `git archive` of a commit, so that the payload can be made again; uncommitted changes
    are not in it. It also leaves out bin/ and obj/: an obj/ with the host's package paths makes a guest's
    build fail in a way that looks like a fault of the SDK.

    The restore runs on that archive and not on the checkout. `dotnet restore --packages <folder>` points
    every project's obj/project.assets.json at that folder, which would break the next build of a checkout
    until it is restored again.

    The last step restores the suite once more, with a NuGet.config that clears every source and every
    fallback folder and names only the feed. A package that came from a folder of this PC and never landed
    in the feed is then named here, before some 300 MB are copied into a guest.

    Source.zip does not hold McpServer/OutlookAI.McpServer.Tests/live-fixtures/live-test-settings.json.
    It names one guest's stores, so git ignores it and every guest needs its own, which
    Testbed/host/New-LiveTestSettings.ps1 makes. Without it the live tests refuse to run.

    It only builds on the host and takes no -VMName. The next command, Testbed/host/Copy-ToGuest.ps1,
    names the guest. It needs the .NET SDK and the internet.

.PARAMETER RepoRoot
    Repository root. Defaults to two levels above this script.

.PARAMETER OutDir
    Where the files land. Default: .work/testbed-livetier-payload under the repository root, which git
    ignores. The script empties folders in it, so one outside .work that already holds them is refused.

.PARAMETER SdkInstallerPath
    The staged .NET SDK installer to check. Never copied or downloaded. Default: the file
    Testbed/media/media.json names, in .work\media.

.PARAMETER ExpectedSha512
    The SHA-512 the staged installer must have, or the script stops. Default: the one
    Testbed/media/media.json records. Another installer needs its own, from Microsoft.

.PARAMETER Ref
    The commit to archive. HEAD by default.

.PARAMETER SkipSource
    Leave Source.zip alone and reuse what an earlier run staged.

.PARAMETER SkipPackages
    Leave NuGet.zip alone, for when only the source changed. A new PackageReference needs a new feed.

.PARAMETER SkipFeedVerify
    Skip the offline restore at the end. A package missing from the feed then shows up only on the guest.

.EXAMPLE
    pwsh -File Testbed/host/Publish-LiveTierPayload.ps1
    pwsh -File Testbed/host/Copy-ToGuest.ps1 -VMName OutlookAI-Indexed -Path .work/testbed-livetier-payload/Source.zip -Destination C:\OutlookAI-Q5\Source.zip
#>
[CmdletBinding()]
param(
    [string] $RepoRoot,
    [string] $OutDir,
    [string] $SdkInstallerPath,
    [string] $ExpectedSha512,
    [string] $Ref = 'HEAD',
    [switch] $SkipSource,
    [switch] $SkipPackages,
    [switch] $SkipFeedVerify
)
# Set here and not in param(): Windows PowerShell 5.1 leaves $PSScriptRoot empty while it evaluates
# param() defaults under -File, and the script would throw before it starts.
if (-not $PSBoundParameters.ContainsKey('RepoRoot')) { $RepoRoot = (Split-Path -Parent (Split-Path -Parent $PSScriptRoot)) }

$ErrorActionPreference = 'Stop'
if (Test-Path Variable:\PSNativeCommandUseErrorActionPreference) {
    $PSNativeCommandUseErrorActionPreference = $false
}

# For Get-FileHash, on the staged SDK installer: Windows PowerShell 5.1 started from PowerShell 7 loads
# 7's copy of the Utility module, which lacks it.
. (Join-Path $PSScriptRoot 'OwnEditionModules.ps1')
# The list of install files, for the SDK's name and hash.
. (Join-Path $PSScriptRoot 'TestbedMedia.ps1')

if (-not $OutDir) { $OutDir = Join-Path $RepoRoot '.work\testbed-livetier-payload' }
# Made absolute: the feed check's NuGet.config names the feed by this path, and NuGet reads a relative
# source against the config file's own folder, so every project's check would fail with "the local source
# doesn't exist". From PowerShell's own folder: .NET would take the one the process started in.
$OutDir = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutDir)
$sdkItem = Get-TestbedMediaItem 'dotnet-sdk'
if (-not $SdkInstallerPath) { $SdkInstallerPath = Join-Path $RepoRoot ".work\media\$($sdkItem.file)" }
if (-not $ExpectedSha512) { $ExpectedSha512 = $sdkItem.sha512 }

# Where each file goes on the guest, for the instructions this script prints.
# Tools/Checks/check-testbed-references.ps1 holds New-LiveTestSettings.ps1 to the same $GuestSourceRoot.
$GuestSourceRoot = 'C:\OutlookAI-Q5\src'
$GuestFeedRoot   = 'C:\OutlookAI-Q5\nuget-offline'
$GuestMediaRoot  = 'C:\OutlookAI-Q5\media'

$sourceZip = Join-Path $OutDir 'Source.zip'
$nugetZip  = Join-Path $OutDir 'NuGet.zip'
$sourceDir = Join-Path $OutDir 'source'
$feedDir   = Join-Path $OutDir 'nuget-offline'
$cacheDir  = Join-Path $OutDir 'package-cache'
$checkDir  = Join-Path $OutDir 'feed-check'

# The helpers the scripts share: Say, and Invoke-NativeCommand, through which every program is called, so
# that Windows PowerShell 5.1 does not end the script on a program's first line on stderr.
. (Join-Path $PSScriptRoot '..\guest\ScriptHelpers.ps1')
$refusal = Get-BuildFolderRefusal $OutDir @('source', 'nuget-offline', 'package-cache', 'feed-check')
if ($refusal) { throw "REFUSING: $refusal" }
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null

# No idle MSBuild workers left behind: on this host they are in the way, and on a guest they would be in
# the next checkpoint.
$env:MSBUILDDISABLENODEREUSE = '1'
$env:DOTNET_CLI_TELEMETRY_OPTOUT = '1'
$env:DOTNET_NOLOGO = '1'
function SizeMb([string] $path) { return [math]::Round((Get-Item -LiteralPath $path).Length / 1MB, 1) }

# ---------------------------------------------------------------------------------------------
# 1. The SDK installer, checked and not made.
# ---------------------------------------------------------------------------------------------
Say '== The SDK installer =='
if (-not (Test-Path -LiteralPath $SdkInstallerPath)) {
    Say "  NOT STAGED: $SdkInstallerPath"
    Say '  Testbed/host/Get-TestbedMedia.ps1 -Id dotnet-sdk -Execute fetches it.'
    Say '  Everything below still runs; only the hash is missing.'
}
else {
    $sdkHash = (Get-FileHash -LiteralPath $SdkInstallerPath -Algorithm SHA512).Hash
    Say "  file    $SdkInstallerPath"
    Say "  size    $(SizeMb $SdkInstallerPath) MB"
    Say "  sha512  $sdkHash"
    $wanted = $ExpectedSha512.Trim().Replace('-', '').ToUpperInvariant()
    if ($sdkHash -ne $wanted) {
        throw @"
The staged installer is not the expected file.

  expected  $wanted
  actual    $sdkHash
  file      $SdkInstallerPath

A mismatch means "check which version you staged", not necessarily "the file is bad".
"@
    }
    Say '  MATCHES the expected hash.'
}

# ---------------------------------------------------------------------------------------------
# 2. Source.zip, from a commit and not from the working tree.
# ---------------------------------------------------------------------------------------------
Say ''
Say '== Source =='
if (-not $SkipSource) {
    if (Test-Path -LiteralPath $sourceZip) { Remove-Item -LiteralPath $sourceZip -Force }
    # Its stderr is merged in, because git's own complaint goes into the error below.
    $resolved = (@(Invoke-NativeCommand { & git -C $RepoRoot rev-parse --verify $Ref 2>&1 }) | Out-String).Trim()
    if ($LASTEXITCODE -ne 0) { throw "git could not resolve '$Ref' in $RepoRoot - $resolved" }

    $dirty = @(Invoke-NativeCommand { & git -C $RepoRoot status --porcelain })
    if ($dirty.Count -gt 0) {
        Say "  NOTE the working tree has $($dirty.Count) uncommitted change(s). They are NOT in this"
        Say '       archive - it is built from a commit on purpose. Commit first if the guest is'
        Say '       meant to see them.'
    }

    Say "  archiving $Ref ($resolved)"
    Invoke-NativeCommand { & git -C $RepoRoot archive --format=zip -o $sourceZip $resolved }
    if ($LASTEXITCODE -ne 0) { throw "git archive failed (exit $LASTEXITCODE)." }
    Say "  Source.zip  $(SizeMb $sourceZip) MB  -> expand on the guest into $GuestSourceRoot"
}
else {
    if (-not (Test-Path -LiteralPath $sourceZip)) { throw "-SkipSource, but $sourceZip does not exist." }
    Say "  reusing $sourceZip  ($(SizeMb $sourceZip) MB)"
}

# The restore below runs on the archive, not on the checkout: see the help. Expanded only for a restore or for the
# feed's check: with -SkipPackages and no feed of an earlier run beside it, neither runs. Expanded by .NET itself:
# under Windows PowerShell 5.1, Expand-Archive takes minutes for these 950 files on a busy PC.
# Only the projects under McpServer/: the add-in at the repository root is a VSTO project, which `dotnet restore`
# cannot read.
$projects = @()
if (Test-Path -LiteralPath $sourceDir) { Remove-Item -LiteralPath $sourceDir -Recurse -Force }
if (-not $SkipPackages -or (-not $SkipFeedVerify -and (Test-Path -LiteralPath $feedDir))) {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    [System.IO.Compression.ZipFile]::ExtractToDirectory($sourceZip, $sourceDir)

    $projects = @(Get-ChildItem -Path (Join-Path $sourceDir 'McpServer') -Filter '*.csproj' -Recurse -File |
            Sort-Object FullName)
    if ($projects.Count -eq 0) {
        throw "No .csproj under $sourceDir\McpServer. Either the archive is wrong or the projects moved, and either way nothing below would prove anything."
    }
    Say "  $($projects.Count) project(s) in the archive:"
    foreach ($p in $projects) { Say ("    " + $p.Name) }
}

# ---------------------------------------------------------------------------------------------
# 3. NuGet.zip - the offline folder feed. PackageFeedStore.ps1 keeps it for every run that needs the same
#    packages: change what goes into it here and raise $PackageFeedSchema there.
# ---------------------------------------------------------------------------------------------
Say ''
Say '== Packages =='
if (-not $SkipPackages) {
    foreach ($d in @($cacheDir, $feedDir)) {
        if (Test-Path -LiteralPath $d) { Remove-Item -LiteralPath $d -Recurse -Force }
        New-Item -ItemType Directory -Force -Path $d | Out-Null
    }

    foreach ($p in $projects) {
        Say "  restoring $($p.Name)"
        $log = Join-Path $OutDir ("restore-" + [IO.Path]::GetFileNameWithoutExtension($p.Name) + ".log")
        # To a file and not through a pipe: a restore that starts children of its own can hold the pipe
        # open long after it has finished.
        Invoke-NativeCommand { & dotnet restore $p.FullName --packages $cacheDir 2>&1 } |
            Out-File -LiteralPath $log
        if ($LASTEXITCODE -ne 0) {
            Write-Host (Get-Content -LiteralPath $log -Tail 40 | Out-String)
            throw "dotnet restore failed for $($p.Name) (exit $LASTEXITCODE). Full log: $log"
        }
    }

    # Flattened to .nupkg files: NuGet reads a folder source in either layout, and this one is smaller
    # than the extracted cache.
    $nupkgs = @(Get-ChildItem -Path $cacheDir -Filter '*.nupkg' -Recurse -File)
    if ($nupkgs.Count -eq 0) { throw "The restore produced no .nupkg under $cacheDir, so there is nothing to ship." }
    foreach ($n in $nupkgs) {
        Copy-Item -LiteralPath $n.FullName -Destination (Join-Path $feedDir $n.Name) -Force
    }
    $feedBytes = ($nupkgs | Measure-Object -Property Length -Sum).Sum
    Say "  $($nupkgs.Count) package(s), $([math]::Round($feedBytes / 1MB, 1)) MB"

    if (Test-Path -LiteralPath $nugetZip) { Remove-Item -LiteralPath $nugetZip -Force }
    Compress-Archive -Path (Join-Path $feedDir '*') -DestinationPath $nugetZip
    Say "  NuGet.zip  $(SizeMb $nugetZip) MB  -> expand on the guest into $GuestFeedRoot"
}
else {
    if (-not (Test-Path -LiteralPath $nugetZip)) { throw "-SkipPackages, but $nugetZip does not exist." }
    Say "  reusing $nugetZip  ($(SizeMb $nugetZip) MB)"
    # The check below is of this archive, and not of a folder that an earlier run packed it from.
    if (-not $SkipFeedVerify -and (Test-Path -LiteralPath $feedDir)) {
        Remove-Item -LiteralPath $feedDir -Recurse -Force
        [System.IO.Compression.ZipFile]::ExtractToDirectory($nugetZip, $feedDir)
    }
}

# ---------------------------------------------------------------------------------------------
# 4. The feed is proven to be complete here, where a fix is cheap.
# ---------------------------------------------------------------------------------------------
Say ''
Say '== Feed check =='
if ($SkipFeedVerify) {
    Say '  SKIPPED by -SkipFeedVerify. The guest is now the place this gets discovered.'
}
elseif (-not (Test-Path -LiteralPath $feedDir)) {
    Say "  SKIPPED: $feedDir does not exist (this run reused a zip it did not build)."
    Say '  Re-run without -SkipPackages to check the feed.'
}
else {
    if (Test-Path -LiteralPath $checkDir) { Remove-Item -LiteralPath $checkDir -Recurse -Force }
    New-Item -ItemType Directory -Force -Path $checkDir | Out-Null

    # The same config Install-DotnetSdk.ps1 writes on the guest: every source and every fallback folder
    # cleared, and the feed named once. --configfile makes this an offline test on a PC that has a network.
    $checkConfig = Join-Path $checkDir 'NuGet.config'
    Set-Content -LiteralPath $checkConfig -Encoding UTF8 -Value @"
<?xml version="1.0" encoding="utf-8"?>
<configuration>
  <packageSources>
    <clear />
    <add key="testbed-offline" value="$feedDir" />
  </packageSources>
  <fallbackPackageFolders>
    <clear />
  </fallbackPackageFolders>
</configuration>
"@

    $checkPackages = Join-Path $checkDir 'packages'
    $ok = $true
    foreach ($p in $projects) {
        $log = Join-Path $OutDir ("feedcheck-" + [IO.Path]::GetFileNameWithoutExtension($p.Name) + ".log")
        Invoke-NativeCommand { & dotnet restore $p.FullName --configfile $checkConfig --packages $checkPackages 2>&1 } |
            Out-File -LiteralPath $log
        if ($LASTEXITCODE -ne 0) {
            $ok = $false
            Write-Host (Get-Content -LiteralPath $log -Tail 30 | Out-String)
            Say "  FAIL $($p.Name) cannot restore from the feed alone. Log: $log"
        }
        else {
            Say "  OK   $($p.Name)"
        }
    }
    Remove-Item -LiteralPath $checkDir -Recurse -Force -ErrorAction SilentlyContinue
    if (-not $ok) {
        throw 'The feed is not self-sufficient. A guest would fail the same way, 300 MB of copy-in later. The log above names the package.'
    }
    Say '  The feed restores the whole suite with every other source cleared.'
}

# ---------------------------------------------------------------------------------------------
Say ''
Say "Payload in $OutDir"
Say ''
Say 'Copy in - one machine at a time, and say which (Testbed/README.md section 4a):'
Say "  pwsh -File Testbed/host/Copy-ToGuest.ps1 -VMName <guest> -Path $sourceZip -Destination C:\OutlookAI-Q5\Source.zip"
Say "  pwsh -File Testbed/host/Copy-ToGuest.ps1 -VMName <guest> -Path $nugetZip  -Destination C:\OutlookAI-Q5\NuGet.zip"
Say "  pwsh -File Testbed/host/Copy-ToGuest.ps1 -VMName <guest> -Path $SdkInstallerPath -Destination $GuestMediaRoot\$(Split-Path -Leaf $SdkInstallerPath)"
Say ''
Say 'Then on the guest, in an ELEVATED shell (PowerShell Direct is fine - no COM in any of this):'
Say "  Expand-Archive C:\OutlookAI-Q5\Source.zip -DestinationPath $GuestSourceRoot -Force"
Say "  Expand-Archive C:\OutlookAI-Q5\NuGet.zip  -DestinationPath $GuestFeedRoot   -Force"
Say "  .\Install-DotnetSdk.ps1 -ExpectedSha512 $ExpectedSha512 -Execute"
Say ''
Say 'STILL MISSING ON THE GUEST, and this payload deliberately does not carry it: the gitignored live-test'
Say 'settings at'
Say '  McpServer\OutlookAI.McpServer.Tests\live-fixtures\live-test-settings.json'
Say 'It names that guest''s stores, so it is per-guest. Render it here once the guest''s values are recorded'
Say 'in Testbed/testbed.json - pwsh -File Testbed/host/New-LiveTestSettings.ps1 -VMName <guest> - and copy'
Say 'it in with the line that prints. Without it the live tier has no write allowlist, which is a refusal,'
Say 'not a pass.'
Say ''
Say 'And once the tier itself runs: everything that TOUCHES OUTLOOK goes through'
Say 'Testbed/guest/Register-InteractiveTask.ps1. Outlook cannot finish starting in session 0, so a'
Say '`dotnet test --filter Category=Live` driven straight over PowerShell Direct hangs.'
