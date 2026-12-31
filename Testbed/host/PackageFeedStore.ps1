# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1
<#
.SYNOPSIS
    THE PACKAGES A REVISION NEEDS, ready before a run takes a test machine: staged once for each set of
    packages, whichever checkout or revision asks, and proven to be the stored file each time they are used.
    Dot-sourced by the two runners; it does nothing by itself.

.DESCRIPTION
    WHY (2026-12-28). Since the move to .NET 11 (Q172) the build VMs' base checkpoint holds a feed
    without three packages the project uses, so every run found that out on the VM: a first attempt,
    then Publish-LiveTierPayload.ps1 on the host - seven restores and seven offline proofs - and a
    second attempt, all of it with the VM held. 60 to 115 seconds a run on a quiet PC, 145 to 560 on a
    full one, in every whole run since 2026-12-15, for the same 54 packages. Get-PackageFeed does that
    work before a machine is taken, and once: the next revision with the same key copies one file.

    THE KEY IS WHAT DECIDES WHICH PACKAGES A RESTORE TAKES, and nothing else, so that a set is staged once:
    of every project, property and target file of the commit its elements about packages, frameworks and
    SDKs, with the properties and conditions they hang on, and never the file's path or its other text; the whole text of a global.json, a NuGet file or a response file; and the SDK's version,
    which brings packages of its own. Two commits with one key ask for the same packages, because a
    published version never changes on nuget.org and no project names a floating one. The add-in's project
    is left out: dotnet cannot restore it.

    Until 2026-12-29 it was those files' blob ids and the staging script's text. A new line in
    Tools/Build/RiskyCalls.targets or a comment in a project was then another key: 18 keys in 15 hours, all
    of the same 45 packages, and each of them 2 to 13 minutes of staging on a full PC. Changed what
    Publish-LiveTierPayload.ps1 puts in NuGet.zip? Raise $PackageFeedSchema: the script is not in the key.

    A WRONG FILE CANNOT PASS UNNOTICED, and four things see to it:
      - the store's record holds the whole key and the archive's SHA-256, and the copy a run gets is
        hashed after it was copied; anything that differs is staged afresh;
      - an entry is written beside its place and moved there whole, under a lock of its key, so a run
        that was stopped leaves none that is half there;
      - the machine's own restore still decides: it has that feed and no network, so a package that is
        not there ends the restore by name, and the runner then stages the revision's own packages and
        starts again, as it always did;
      - and a restore that took another version than the one asked for, because the feed has only that,
        counts as a package that is not there (Invoke-BuildVmRun.ps1's Get-ApproximatedPackages).

    WHERE: .work\package-feeds\ of the main checkout, one folder a key, shared by every worktree. This
    PC clears .work of what was not touched for 31 days, and a use touches the entry.
#>

$PackageFeedFolder = '.work\package-feeds'
$PackageFeedSchema = 2
$PackageFeedArchive = 'NuGet.zip'
# The files of a commit that can decide what a restore takes: git's paths, forward slashes. Those MSBuild reads give
# the elements below, the others their whole text.
$PackageFeedInputs = '(?i)(\.(proj|csproj|vbproj|fsproj|props|targets|rsp)|(^|/)(global\.json|nuget\.config|packages\.config|packages\.lock\.json|dotnet-tools\.json))$'
$PackageFeedMSBuild = '(?i)\.(proj|csproj|vbproj|fsproj|props|targets)$'
$PackageFeedAddInProject = 'OutlookAI.csproj'
# The items that name a package, or a framework that brings some, and the properties that choose between them. A
# reference to another project names none: that project's own file does.
$PackageFeedItems = '(?i)^(.*Package(Reference|Version|Download)|DotNetCliToolReference|FrameworkReference|Known.*(Pack|Reference)|Sdk)$'
$PackageFeedProperties = '(?i)^(Target(Framework|Platform).*|RuntimeIdentifiers?|RuntimeFrameworkVersion|SelfContained|Publish(Aot|Trimmed|ReadyToRun|SingleFile)|Use(WPF|WindowsForms|AppHost)|DisableImplicit.*|EnableWindowsTargeting|.*(NuGet|Package|Restore).*)$'

function Get-TextSha256([string] $Text) {
    $sha = [System.Security.Cryptography.SHA256]::Create()
    try { return (($sha.ComputeHash([System.Text.Encoding]::UTF8.GetBytes($Text)) | ForEach-Object { $_.ToString('x2') }) -join '') }
    finally { $sha.Dispose() }
}

function Get-FileSha256([string] $Path) {
    $sha = [System.Security.Cryptography.SHA256]::Create()
    $stream = [System.IO.File]::Open($Path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::Read)
    try { return (($sha.ComputeHash($stream) | ForEach-Object { $_.ToString('x2') }) -join '') }
    finally { $stream.Dispose(); $sha.Dispose() }
}

# One element of a project file as one line: its name, attributes in order of name, and its text or its children; no comment.
function Format-ProjectElement([System.Xml.XmlElement] $Element) {
    $attributes = @($Element.Attributes | Where-Object { $_.Name -ne 'xmlns' } | ForEach-Object { "$($_.Name)=$($_.Value.Trim())" })
    [Array]::Sort($attributes, [System.StringComparer]::Ordinal)
    $children = @($Element.ChildNodes | Where-Object { $_ -is [System.Xml.XmlElement] } | ForEach-Object { Format-ProjectElement $_ })
    if ($children.Count -eq 0 -and $Element.InnerText.Trim()) { $children = @($Element.InnerText.Trim()) }
    return "$($Element.LocalName)($($attributes -join '; '))[$($children -join '; ')]"
}

# What a project, property or target file says about packages, a line each and sorted: the elements above, each under
# the conditions it stands under, and the properties those name, down to the last. Nothing for a file that says
# nothing about them. Throws when the text is no XML.
function Get-PackageDecisions([string] $Text) {
    $xml = New-Object System.Xml.XmlDocument
    $xml.XmlResolver = $null
    $xml.LoadXml($Text)
    $lines = New-Object System.Collections.Generic.List[string]
    foreach ($sdk in @($xml.SelectNodes('//@Sdk') | ForEach-Object { "Sdk=$($_.Value)" })) { if (-not $lines.Contains($sdk)) { $lines.Add($sdk) } }
    $properties = @($xml.SelectNodes("//*[local-name()='PropertyGroup']/*"))
    $chosen = @($xml.SelectNodes('//*') | Where-Object { $_.LocalName -match $PackageFeedItems -and $_.ParentNode.LocalName -ne 'PropertyGroup' })
    $chosen += @($properties | Where-Object { $_.LocalName -match $PackageFeedProperties })
    $named = New-Object System.Collections.Generic.HashSet[string] ([System.StringComparer]::OrdinalIgnoreCase)
    while ($chosen.Count -gt 0) {
        $new = New-Object System.Collections.Generic.List[string]
        foreach ($element in $chosen) {
            $line = Format-ProjectElement $element
            for ($up = $element.ParentNode; $up -is [System.Xml.XmlElement]; $up = $up.ParentNode) {
                if ($up.GetAttribute('Condition')) { $line += " when $($up.GetAttribute('Condition').Trim())" }
            }
            if (-not $lines.Contains($line)) { $lines.Add($line) }
            foreach ($m in [regex]::Matches($line, '\$\((\w+)')) { if ($named.Add($m.Groups[1].Value)) { $new.Add($m.Groups[1].Value) } }
        }
        $chosen = @($properties | Where-Object { $new -contains $_.LocalName })
    }
    $sorted = $lines.ToArray()
    [Array]::Sort($sorted, [System.StringComparer]::Ordinal)
    return $sorted
}

# The key, from the commit's files that can decide a package - each a Path, as git writes it, and its Text - and the
# SDK's version. Pure. Throws when the commit names no project: a key of nothing would be one that every such
# commit shares.
function Get-PackageFeedKey {
    param([object[]] $Files, [string] $SdkVersion)
    if (-not $SdkVersion.Trim()) { throw 'the .NET SDK did not name its version, which is part of the key' }
    $rows = New-Object System.Collections.Generic.List[string]
    $projects = 0
    foreach ($file in @($Files | Where-Object { $_ -and $_.Path -match $PackageFeedInputs -and $_.Path -cne $PackageFeedAddInProject })) {
        if ($file.Path -match '(?i)proj$') { $projects++ }
        $whole = $file.Path -notmatch $PackageFeedMSBuild
        if (-not $whole) {
            try { $decisions = @(Get-PackageDecisions $file.Text) } catch { $whole = $true }
        }
        if ($whole) { $decisions = @("$(($file.Path -split '/')[-1].ToLowerInvariant()) $(Get-TextSha256 $file.Text.Replace("`r`n", "`n"))") }
        if ($decisions.Count -gt 0) { $rows.Add($decisions -join "`n") }
    }
    if ($projects -eq 0) { throw 'the commit names no project whose packages could be staged' }
    # By their characters, not by Sort-Object -Unique: that asks the language's rules, and Windows PowerShell and
    # PowerShell 7 have two sets of those, so each had a key of its own for one commit.
    $sorted = @([System.Linq.Enumerable]::Distinct([string[]]$rows.ToArray()))
    [Array]::Sort($sorted, [System.StringComparer]::Ordinal)
    return (Get-TextSha256 ("schema $PackageFeedSchema`nsdk $($SdkVersion.Trim())`n" + ($sorted -join "`n`n")))
}

# The commit's files that can decide a package, as Get-PackageFeedKey takes them: git packs them once into $Scratch,
# which is one start of a program for all of them.
function Get-PackageFeedFiles([string] $RepoRoot, [string] $Sha, [string] $Scratch) {
    $tree = @(Invoke-NativeCommand { & git -C $RepoRoot -c core.quotePath=false ls-tree -r --name-only $Sha 2>&1 })
    if ($LASTEXITCODE -ne 0) { throw "git could not list $Sha - $(($tree | Select-Object -First 1) | Out-String)" }
    $paths = @($tree | Where-Object { "$_" -match $PackageFeedInputs })
    if ($paths.Count -eq 0) { return @() }
    $said = @(Invoke-NativeCommand { & git -C $RepoRoot archive --format=zip -o $Scratch $Sha -- $paths 2>&1 })
    if ($LASTEXITCODE -ne 0) { throw "git could not pack the project files of $Sha - $(($said | Select-Object -First 1) | Out-String)" }
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [System.IO.Compression.ZipFile]::OpenRead($Scratch)
    try {
        foreach ($entry in @($zip.Entries | Where-Object { $_.Name })) {
            $reader = New-Object System.IO.StreamReader ($entry.Open())
            try { [pscustomobject]@{ Path = $entry.FullName; Text = $reader.ReadToEnd() } } finally { $reader.Dispose() }
        }
    }
    finally { $zip.Dispose() }
}

# A key's folder, its two files and its lock.
function Get-PackageFeedEntry([string] $StoreRoot, [string] $Key) {
    $short = $Key.Substring(0, 24)
    $dir = Join-Path $StoreRoot $short
    return [pscustomobject]@{ Folder = $dir; Archive = (Join-Path $dir $PackageFeedArchive); Record = (Join-Path $dir 'feed.json'); Lock = (Join-Path $StoreRoot "$short.lock") }
}

# Copies a key's archive to $To and proves the copy: '' when it is the stored file, or why it is not to be
# used - in which case nothing is left at $To.
function Copy-StoredPackageFeed {
    param([string] $StoreRoot, [string] $Key, [string] $To)
    $entry = Get-PackageFeedEntry $StoreRoot $Key
    if (-not (Test-Path -LiteralPath $entry.Record) -or -not (Test-Path -LiteralPath $entry.Archive)) { return 'no run has staged them yet' }
    $why = ''
    try {
        $record = [System.IO.File]::ReadAllText($entry.Record) | ConvertFrom-Json
        if ([int]$record.schema -ne $PackageFeedSchema -or -not ([string]$record.key -ceq $Key)) { $why = 'the stored record is of another key' }
        else {
            [System.IO.File]::Copy($entry.Archive, $To, $true)
            if (-not ((Get-FileSha256 $To) -ceq [string]$record.sha256)) { $why = 'the stored archive is not the file its record names' }
        }
    }
    catch { $why = "the stored entry could not be read: $($_.Exception.Message)" }
    if ($why) {
        if (Test-Path -LiteralPath $To) { Remove-Item -LiteralPath $To -Force }
        return $why
    }
    # Used now: this PC's clean-up of .work goes by when a file was last written.
    foreach ($f in @($entry.Archive, $entry.Record)) { try { [System.IO.File]::SetLastWriteTimeUtc($f, [DateTime]::UtcNow) } catch { } }
    return ''
}

# Puts an archive in the store under its key, over whatever is there: made whole beside its place, then moved.
function Save-PackageFeed {
    param([string] $StoreRoot, [string] $Key, [string] $Archive, [string] $MadeBy)
    $entry = Get-PackageFeedEntry $StoreRoot $Key
    $new = "$($entry.Folder).new-$PID"
    if (Test-Path -LiteralPath $new) { Remove-Item -LiteralPath $new -Recurse -Force }
    New-Item -ItemType Directory -Force -Path $new | Out-Null
    try {
        $sha256 = Get-FileSha256 $Archive
        [System.IO.File]::Copy($Archive, (Join-Path $new $PackageFeedArchive), $true)
        [ordered]@{ schema = $PackageFeedSchema; key = $Key; sha256 = $sha256; bytes = (Get-Item -LiteralPath $Archive).Length; packages = @(Get-ArchiveFileNames $Archive).Count; madeBy = $MadeBy; madeUtc = [DateTime]::UtcNow.ToString('o') } |
            ConvertTo-Json | Set-Content -LiteralPath (Join-Path $new 'feed.json') -Encoding UTF8
        if (Test-Path -LiteralPath $entry.Folder) { Remove-Item -LiteralPath $entry.Folder -Recurse -Force }
        [System.IO.Directory]::Move($new, $entry.Folder)
    }
    finally { if (Test-Path -LiteralPath $new) { Remove-Item -LiteralPath $new -Recurse -Force -ErrorAction SilentlyContinue } }
}

# The names of an archive's files, its folders left out.
function Get-ArchiveFileNames([string] $Archive) {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [System.IO.Compression.ZipFile]::OpenRead($Archive)
    try { return @($zip.Entries | Where-Object { $_.Name } | ForEach-Object { $_.Name }) }
    finally { $zip.Dispose() }
}

# An archive of the named files of another, for a machine that has the rest. Returns how many it holds.
function New-ArchiveOfFiles {
    param([string] $From, [string[]] $Names, [string] $To)
    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    if (Test-Path -LiteralPath $To) { Remove-Item -LiteralPath $To -Force }
    $source = [System.IO.Compression.ZipFile]::OpenRead($From)
    try {
        $target = [System.IO.Compression.ZipFile]::Open($To, [System.IO.Compression.ZipArchiveMode]::Create)
        try {
            $n = 0
            foreach ($e in @($source.Entries | Where-Object { $_.Name -and $Names -contains $_.Name })) {
                # A package is a zip already, so it is stored as it is.
                $made = $target.CreateEntry($e.Name, [System.IO.Compression.CompressionLevel]::NoCompression)
                $read = $e.Open()
                try { $write = $made.Open(); try { $read.CopyTo($write) } finally { $write.Dispose() } }
                finally { $read.Dispose() }
                $n++
            }
            return $n
        }
        finally { $target.Dispose() }
    }
    finally { $source.Dispose() }
}

# A commit's packages as $OutDir\NuGet.zip: copied from the store, or staged and then stored. Needs Say and
# Invoke-NativeCommand (Testbed/guest/ScriptHelpers.ps1). $BeforeStaging runs before a staging, which loads
# this host: the runners wait there for the testbed's gate, and it throws when that never opens. -Fresh stages
# them whatever the store holds, for a machine that found those wanting, and puts them in their place - under the
# key's lock, so never while another run copies them. Throws when the packages cannot be had; the caller says what
# it does then.
function Get-PackageFeed {
    param(
        [string] $RepoRoot,
        [string] $Sha,
        [string] $StoreRoot,
        [string] $OutDir,
        [string] $MadeBy,
        [scriptblock] $BeforeStaging,
        [int] $LockMinutes = 15,
        [switch] $Fresh
    )
    New-Item -ItemType Directory -Force -Path $OutDir, $StoreRoot | Out-Null
    $archive = Join-Path $OutDir $PackageFeedArchive
    $script = Join-Path $PSScriptRoot 'Publish-LiveTierPayload.ps1'
    $files = @(Get-PackageFeedFiles $RepoRoot $Sha (Join-Path $OutDir 'projects.zip'))
    $sdk = (@(Invoke-NativeCommand { & dotnet --version 2>&1 }) | Out-String).Trim()
    if ($LASTEXITCODE -ne 0) { throw "dotnet --version failed ($LASTEXITCODE): $sdk" }
    $key = Get-PackageFeedKey -Files $files -SdkVersion $sdk
    $entry = Get-PackageFeedEntry $StoreRoot $key

    # One staging a key at a time: a second run that wants it waits for the first and then copies. A lock that
    # is not given up in time costs this run a staging of its own, and nothing is stored.
    $lock = $null
    $deadline = (Get-Date).AddMinutes($LockMinutes)
    $said = $false
    while ($null -eq $lock) {
        try { $lock = [System.IO.File]::Open($entry.Lock, [System.IO.FileMode]::OpenOrCreate, [System.IO.FileAccess]::ReadWrite, [System.IO.FileShare]::None) }
        catch [System.IO.IOException] {
            if ((Get-Date) -ge $deadline) { break }
            if (-not $said) { Say 'packages: another run is staging the same ones - waiting for it'; $said = $true }
            Start-Sleep -Seconds 2
        }
    }
    try {
        $why = "the store's lock was held for $LockMinutes minutes"
        if ($Fresh) { $why = 'the stored ones did not do' }
        elseif ($null -ne $lock) { $why = Copy-StoredPackageFeed -StoreRoot $StoreRoot -Key $key -To $archive }
        if (-not $why) {
            $count = @(Get-ArchiveFileNames $archive).Count
            Say "packages: $count, from the store ($($key.Substring(0, 12)))"
            return [pscustomobject]@{ Archive = $archive; Key = $key; Staged = $false; Packages = $count }
        }
        if ($null -ne $BeforeStaging) { & $BeforeStaging }
        Say "packages: staged on this host, for every run that needs the same ones - $why"
        $log = Join-Path $OutDir 'publish.log'
        # Its whole transcript goes to a file: it ends with copy-in instructions meant for a person staging a
        # guest by hand, and only the lines about the packages are shown here.
        # ps51-native-stderr-ok: a PowerShell script, not a program - every program it starts goes through its own Invoke-NativeCommand, under 'Continue' inside a try
        & $script -RepoRoot $RepoRoot -Ref $Sha -OutDir $OutDir *> $log
        foreach ($line in @(Get-Content -LiteralPath $log | Where-Object { $_ -match 'package\(s\)|NuGet\.zip  .* MB  |The feed restores|FAIL' })) { Write-Host "  host| $($line.Trim())" }
        if (-not (Test-Path -LiteralPath $archive)) { throw "Publish-LiveTierPayload.ps1 left no $archive - its transcript is $log" }
        foreach ($bulky in @('Source.zip', 'source', 'package-cache', 'nuget-offline')) {
            $p = Join-Path $OutDir $bulky
            if (Test-Path -LiteralPath $p) { Remove-Item -LiteralPath $p -Recurse -Force }
        }
        if ($null -ne $lock) {
            try { Save-PackageFeed -StoreRoot $StoreRoot -Key $key -Archive $archive -MadeBy $MadeBy }
            catch { Say "packages: not stored for the next run: $($_.Exception.Message)" }
        }
        return [pscustomobject]@{ Archive = $archive; Key = $key; Staged = $true; Packages = @(Get-ArchiveFileNames $archive).Count }
    }
    finally { if ($null -ne $lock) { $lock.Dispose() } }
}
