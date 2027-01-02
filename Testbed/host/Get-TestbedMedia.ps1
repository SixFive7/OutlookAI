# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    Fetches the install files the testbed and a release are built from, checks each against its recorded
    hash, and makes the disc images Office is installed from.

.DESCRIPTION
    Run it on the host, which has a network; nothing on a guest downloads. Testbed/MEDIA.md says what each
    file is for, Testbed/media/media.json has the list: name, version, length, hash, address.

    A file that is there is checked and not fetched again. One that is missing is downloaded under another
    name and gets its own once its hash is right. A file that is there and is wrong is named and left alone.
    The Windows image has no address to download from: get it from the page the script names and put it in
    the same folder, and the script checks it.

    Office comes through Microsoft's Office Deployment Tool, with the configuration of each version
    (Testbed/media/office-*.xml): setup.exe /download, every file checked, and then one disc image that holds
    the files, setup.exe and all the configurations. The downloaded folder goes once the image has it. An
    image that is there counts as done, because it gets its name only after its files were checked. Only its
    size is looked at then: one smaller than its files is a copy that broke off. Delete an image to have it
    made again, with a configuration that changed for one.

.PARAMETER Id
    Only these, by their id in the list. The build VM needs windows and dotnet-sdk. Default: all.

.PARAMETER Destination
    Where they go. Default: .work\media of this checkout, where every script looks. A folder inside a
    checkout has to be gitignored.

.PARAMETER Execute
    Fetch what is missing. Without it nothing is downloaded or written: what is there is checked.

.PARAMETER SelfTest
    Checks the list against MEDIA.md, the configurations, and the check of a file on files of its own. No network.

.EXAMPLE
    pwsh -File Testbed/host/Get-TestbedMedia.ps1
    pwsh -File Testbed/host/Get-TestbedMedia.ps1 -Execute
    pwsh -File Testbed/host/Get-TestbedMedia.ps1 -Id windows,dotnet-sdk -Execute
#>
[CmdletBinding()]
param(
    [string[]] $Id,
    [string] $Destination,
    [switch] $Execute,
    [switch] $SelfTest
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'OwnEditionModules.ps1')
. (Join-Path $PSScriptRoot '..\guest\ScriptHelpers.ps1')
. (Join-Path $PSScriptRoot 'TestbedMedia.ps1')

$RepoRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$list = Get-TestbedMediaList

# What is wrong with the Office files setup.exe fetched into $Folder: one that is missing, one that is not
# the recorded one, and one the list does not have. The whole folder goes into the image and is deleted after it,
# so beside Office's files it may hold setup.exe and the configurations, and nothing else.
function Get-OfficeFolderProblem {
    param($Office, [string] $Folder)
    foreach ($f in $Office.files) {
        $at = [System.IO.Path]::Combine($Folder, ([string]$f.path).Replace('/', '\'))
        $problem = "$at did not come"
        if (Test-Path -LiteralPath $at) { $problem = Get-MediaFileProblem -Path $at -Bytes $f.bytes -Hash $f.sha256 }
        if ($problem) { $problem }
    }
    $known = @($Office.files | ForEach-Object { $_.path })
    $root = $Folder.TrimEnd('\').Length + 1
    foreach ($f in @(Get-ChildItem -LiteralPath $Folder -Recurse -File -Force)) {
        $path = $f.FullName.Substring($root).Replace('\', '/')
        if ($known -notcontains $path -and $path -ne 'setup.exe' -and $path -notmatch '^office-[^/]+\.xml$') { "$($f.FullName) is not in the list" }
    }
}

# Why an image that is there is not the one this script made, or ''. Its contents were checked when it was made, and it
# is larger than they are together: one that is smaller is what an interrupted copy leaves.
function Get-ImageProblem {
    param($Office, [string] $Image)
    $holds = [long](@($Office.files) | Measure-Object -Property bytes -Sum).Sum
    $length = (Get-Item -LiteralPath $Image).Length
    if ($length -lt $holds) { return "$Image is $length bytes, less than the $holds of the files in it: a copy that broke off. Delete it, and copy it again or let -Execute make it" }
    return ''
}

if ($SelfTest) {
    Start-SelfTest
    Write-Host 'Get-TestbedMedia -SelfTest: the list, the configurations, the check of a file. No network.'
    $ids = @($list.files | ForEach-Object { $_.id }) + @($list.office | ForEach-Object { $_.id })
    Assert-SelfTestEqual 'no id stands twice' $ids.Count @($ids | Select-Object -Unique).Count
    $document = [System.IO.File]::ReadAllText((Join-Path $RepoRoot 'Testbed\MEDIA.md'))
    $invariant = [System.Globalization.CultureInfo]::InvariantCulture
    foreach ($f in $list.files) {
        $hash = [string]$f.sha256 + [string]$f.sha512
        Assert-SelfTestTrue "$($f.id) has a length, one hash, and an address or a page" ($f.bytes -gt 0 -and $hash -match '^([0-9A-Fa-f]{64}|[0-9A-Fa-f]{128})$' -and ([bool]$f.url -xor [bool]$f.page))
        foreach ($said in $f.file, $hash, ([long]$f.bytes).ToString('N0', $invariant), ([string]$f.url + [string]$f.page)) {
            Assert-SelfTestTrue "MEDIA.md says of $($f.id) what the list says: $said" $document.Contains($said)
        }
        if ($f.url) { Assert-SelfTestTrue "$($f.id)'s address is https and gives the file of its name" ($f.url.StartsWith('https://') -and $f.url.EndsWith('/' + $f.file)) }
    }
    foreach ($o in $list.office) {
        $text = [System.IO.File]::ReadAllText((Join-Path $RepoRoot $o.configuration))
        $xml = [xml]$text
        Assert-SelfTestEqual "$($o.id)'s configuration asks for the version of the list" $o.version $xml.Configuration.Add.Version
        Assert-SelfTestTrue 'its image is named after it, and MEDIA.md names both' ($o.image.Contains($o.version) -and $document.Contains($o.image) -and $document.Contains("**$($o.version)**"))
        Assert-SelfTestTrue 'it holds no product key' (-not [regex]::IsMatch($text, '(?i)PIDKEY|[A-Z0-9]{5}(-[A-Z0-9]{5}){4}'))
        Assert-SelfTestTrue 'it never installs the new Outlook' ($o.version -notlike '16.0.17932.*' -or $xml.SelectNodes("//ExcludeApp[@ID='OutlookForWindows']").Count -eq 1)
        Assert-SelfTestEqual 'updates are off' 'FALSE' $xml.Configuration.Updates.Enabled
        Assert-SelfTestTrue 'every file of it stands under Office/' (@($o.files | Where-Object { $_.path -notlike 'Office/*' -or $_.sha256 -notmatch '^[0-9a-f]{64}$' }).Count -eq 0 -and @($o.files).Count -gt 5)
    }
    # The guest's script is copied in alone, so it holds this one hash itself.
    $guest = [System.IO.File]::ReadAllText((Join-Path $RepoRoot 'Testbed\guest\Install-OutlookAIAddIn.ps1'))
    Assert-SelfTestTrue 'the guest''s add-in script expects the same VSTO runtime' $guest.Contains((Get-TestbedMediaItem 'vsto-runtime').sha256.ToUpperInvariant())
    $scratch = Join-Path ([System.IO.Path]::GetTempPath()) ('media-selftest-' + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path (Join-Path $scratch 'Office') | Out-Null
    try {
        $file = Join-Path $scratch 'Office\a.dat'
        [System.IO.File]::WriteAllText($file, 'abc')
        $abc = 'BA7816BF8F01CFEA414140DE5DAE2223B00361A396177A9CB410FF61F20015AD'
        Assert-SelfTestTrue 'the right file has no problem' ($null -eq (Get-MediaFileProblem -Path $file -Bytes 3 -Hash $abc.ToLowerInvariant()))
        Assert-SelfTestTrue 'nor by SHA-512' ($null -eq (Get-MediaFileProblem -Path $file -Bytes 3 -Hash 'DDAF35A193617ABACC417349AE20413112E6FA4E89A97EA20A9EEEE64B55D39A2192992A274FC1A836BA3C23A3FEEBBD454D4423643CE80E2A9AC94FA54CA49F'))
        Assert-SelfTestTrue 'another length is told' ([string](Get-MediaFileProblem -Path $file -Bytes 4 -Hash $abc)).Contains('3 bytes')
        Assert-SelfTestTrue 'and another content' ([string](Get-MediaFileProblem -Path $file -Bytes 3 -Hash ('0' * 64))).Contains('SHA256')
        Assert-SelfTestThrows 'a file that is there and wrong is refused, not fetched again' { Get-VerifiedDownload -Path $file -Url 'https://localhost/never' -Bytes 3 -Hash ('0' * 64) } 'Look at it'
        $office = [pscustomobject]@{ files = @([pscustomobject]@{ path = 'Office/a.dat'; bytes = 3; sha256 = $abc }) }
        Assert-SelfTestEqual 'a complete Office folder has no problem' 0 @(Get-OfficeFolderProblem -Office $office -Folder $scratch).Count
        [System.IO.File]::WriteAllText((Join-Path $scratch 'Office\b.dat'), 'x')
        $office.files += [pscustomobject]@{ path = 'Office/c.dat'; bytes = 1; sha256 = $abc }
        Assert-SelfTestEqual 'one file short and one too many are two' 2 @(Get-OfficeFolderProblem -Office $office -Folder $scratch).Count
        foreach ($beside in 'setup.exe', 'office-ltsc2024.xml', 'notes.txt') { [System.IO.File]::WriteAllText((Join-Path $scratch $beside), 'x') }
        $three = @(Get-OfficeFolderProblem -Office $office -Folder $scratch)
        Assert-SelfTestEqual 'setup.exe and a configuration belong beside them, and somebody''s own file does not: the folder is deleted later' '3|True' "$($three.Count)|$(@($three | Where-Object { $_.EndsWith('notes.txt is not in the list') }).Count -eq 1)"
        $image = Join-Path $scratch 'image.iso'
        [System.IO.File]::WriteAllText($image, 'abc')
        Assert-SelfTestTrue 'an image smaller than its files is a copy that broke off' (Get-ImageProblem -Office $office -Image $image).Contains('broke off')
        [System.IO.File]::WriteAllText($image, 'abcd and the rest')
        Assert-SelfTestEqual 'and a larger one may be whole' '' (Get-ImageProblem -Office $office -Image $image)
    }
    finally { Remove-Item -LiteralPath $scratch -Recurse -Force }
    exit (Complete-SelfTest)
}

$all = @($list.files | ForEach-Object { $_.id }) + @($list.office | ForEach-Object { $_.id })
if ($Id) { $Id = @(Split-CommaList $Id) } else { $Id = $all }
foreach ($i in $Id) { if ($all -notcontains $i) { throw "The list has no '$i'. It has: $($all -join ', ')." } }

if (-not $Destination) { $Destination = Join-Path $RepoRoot '.work\media' }
$Destination = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Destination).TrimEnd('\')
if (($Destination + '\').StartsWith($RepoRoot.TrimEnd('\') + '\', [System.StringComparison]::OrdinalIgnoreCase)) {
    Invoke-NativeCommand { & git -C $RepoRoot check-ignore -q ($Destination + '\x') 2>&1 } | Out-Null
    if ($LASTEXITCODE -ne 0) { throw "REFUSING: $Destination is inside this checkout and git does not ignore it. A public repository holds none of these files." }
}
if ($Execute) { New-Item -ItemType Directory -Force -Path $Destination | Out-Null }

Write-Host "Install files in $Destination"
$open = @()
foreach ($f in @($list.files | Where-Object { $Id -contains $_.id })) {
    $path = Join-Path $Destination $f.file
    Write-Host "$($f.id), $($f.version)"
    if (-not (Test-Path -LiteralPath $path)) {
        if ($f.page) {
            $open += "$($f.id): get $($f.file) by hand from $($f.page) (Testbed/MEDIA.md says how, and what to do when the page gives another one)"
            continue
        }
        if (-not $Execute) { $open += "$($f.id): $($f.file) is missing; -Execute fetches it"; continue }
    }
    try {
        [void](Get-VerifiedDownload -Path $path -Url $f.url -Bytes $f.bytes -Hash ([string]$f.sha256 + [string]$f.sha512))
        Write-Host "  right       $path"
        Write-Host "  its hash    $($f.sha256)$($f.sha512)"
    }
    catch { $open += "$($f.id): $($_.Exception.Message)" }
}

foreach ($o in @($list.office | Where-Object { $Id -contains $_.id })) {
    $image = Join-Path $Destination $o.image
    Write-Host "$($o.id), $($o.version)"
    if (Test-Path -LiteralPath $image) {
        $problem = Get-ImageProblem -Office $o -Image $image
        if ($problem) { $open += "$($o.id): $problem" } else { Write-Host "  made before $image" }
        continue
    }
    if (-not $Execute) { $open += "$($o.id): $($o.image) is missing; -Execute fetches its files and makes it"; continue }
    try {
        # The tool is a self-extracting cabinet that wants administrator rights to unpack itself. Windows' own
        # tar reads the cabinet without them.
        $tool = Get-TestbedMediaItem 'office-tool'
        $archive = Get-VerifiedDownload -Path (Join-Path $Destination $tool.file) -Url $tool.url -Bytes $tool.bytes -Hash $tool.sha256
        $folder = Join-Path $Destination $o.id
        New-Item -ItemType Directory -Force -Path $folder | Out-Null
        Invoke-NativeCommand { & "$env:SystemRoot\System32\tar.exe" -xf $archive -C $folder setup.exe 2>&1 } | Out-Host
        if ($LASTEXITCODE -ne 0) { throw "tar could not take setup.exe out of $archive (exit code $LASTEXITCODE)" }
        Get-ChildItem -LiteralPath (Join-Path $RepoRoot 'Testbed\media') -Filter 'office-*.xml' | Copy-Item -Destination $folder -Force
        $configuration = Join-Path $folder (Split-Path -Leaf $o.configuration)
        Write-Host "  fetching    Office's files into $folder with setup.exe /download, some minutes"
        # /download fills the folder it is started in.
        $setup = Start-Process -FilePath (Join-Path $folder 'setup.exe') -ArgumentList '/download', "`"$configuration`"" -WorkingDirectory $folder -WindowStyle Hidden -PassThru -Wait
        if ($setup.ExitCode -ne 0) { throw "setup.exe /download ended with exit code $($setup.ExitCode). Does Microsoft still have $($o.version)? Testbed/MEDIA.md says what to do when it does not" }
        $problems = @(Get-OfficeFolderProblem -Office $o -Folder $folder)
        if ($problems.Count -gt 0) { throw ($problems -join '; ') }
        $used = New-DiscImage -SourceDir $folder -IsoPath "$image.part" -Label $o.label
        Move-Item -LiteralPath "$image.part" -Destination $image
        Remove-Item -LiteralPath $folder -Recurse -Force
        Write-Host "  made        $image, with $used"
    }
    catch { $open += "$($o.id): $($_.Exception.Message)" }
}

Write-Host ''
if ($open.Count -gt 0) {
    Write-Host "OPEN: $($open.Count)"
    foreach ($o in $open) { Write-Host "  $o" }
    exit 1
}
Write-Host "COMPLETE: all $($Id.Count) are there, and every file but a disc image made before was checked now."
exit 0
