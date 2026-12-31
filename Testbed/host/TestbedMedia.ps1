# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1
<#
.SYNOPSIS
    The install files the testbed and a release are built from, and the disc images they go into a guest on.
    Dot-sourced, not run: Testbed/host/Get-TestbedMedia.ps1 is the script that fetches them.

.DESCRIPTION
    Testbed/media/media.json is the one place that says which file: its name, version, length, hash and
    address. Whatever needs one of those values asks Get-TestbedMediaItem for it.
#>

$script:TestbedMediaListPath = [System.IO.Path]::Combine((Split-Path -Parent $PSScriptRoot), 'media', 'media.json')

function Get-TestbedMediaList {
    return ([System.IO.File]::ReadAllText($script:TestbedMediaListPath) | ConvertFrom-Json)
}

# One file of the list, by its id; an id the list does not have is a mistake in the caller.
function Get-TestbedMediaItem {
    param([Parameter(Mandatory = $true)] [string] $Id)
    $item = @((Get-TestbedMediaList).files | Where-Object { $_.id -eq $Id })
    if ($item.Count -ne 1) { throw "Testbed/media/media.json has $($item.Count) files with the id '$Id'." }
    return $item[0]
}

# What is wrong with the file at $Path, held to a length and a hash - or nothing. The hash is SHA-256 or,
# as Microsoft publishes .NET's, SHA-512: its length says which.
function Get-MediaFileProblem {
    param([string] $Path, [long] $Bytes, [string] $Hash)
    $length = (Get-Item -LiteralPath $Path).Length
    if ($Bytes -and $length -ne $Bytes) { return "$Path is $length bytes, where the list has $Bytes" }
    $algorithm = 'SHA256'
    if ($Hash.Length -eq 128) { $algorithm = 'SHA512' }
    $is = (Get-FileHash -LiteralPath $Path -Algorithm $algorithm).Hash
    if ($is -ne $Hash) { return "$Path has $algorithm $is, where the list has $Hash" }
    return $null
}

# The file at $Path, downloaded when it is not there, or a throw. A download has another name until it has
# been checked, so one that broke off never looks like the file; a file that is there and is wrong stays.
function Get-VerifiedDownload {
    param([string] $Path, [string] $Url, [long] $Bytes, [string] $Hash)
    $at = $Path
    if (-not (Test-Path -LiteralPath $Path)) {
        $at = "$Path.part"
        Write-Host "  fetching    $Url"
        Invoke-NativeCommand { & curl.exe -sSfL -o $at $Url 2>&1 } | Out-Host
        if ($LASTEXITCODE -ne 0) { throw "could not download $Url (curl exit code $LASTEXITCODE)" }
    }
    $problem = Get-MediaFileProblem -Path $at -Bytes $Bytes -Hash $Hash
    if ($problem) { throw "$problem. Look at it before anything else." }
    if ($at -ne $Path) { Move-Item -LiteralPath $at -Destination $Path }
    return $Path
}

function Find-Oscdimg {
    param([string] $Explicit)

    if ($Explicit) {
        if (Test-Path -LiteralPath $Explicit) { return (Resolve-Path -LiteralPath $Explicit).ProviderPath }
        throw "-OscdimgPath was given but there is nothing at: $Explicit"
    }

    $onPath = Get-Command 'oscdimg.exe' -ErrorAction SilentlyContinue
    if ($onPath) { return $onPath.Source }

    $kitRoots = New-Object System.Collections.Generic.List[string]
    foreach ($key in @('HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows Kits\Installed Roots',
                       'HKLM:\SOFTWARE\Microsoft\Windows Kits\Installed Roots')) {
        try {
            $value = (Get-ItemProperty -Path $key -Name 'KitsRoot10' -ErrorAction Stop).KitsRoot10
            if ($value) { $kitRoots.Add($value) }
        }
        catch { }
    }
    foreach ($guess in @("${env:ProgramFiles(x86)}\Windows Kits\10", "$env:ProgramFiles\Windows Kits\10")) {
        if ($guess) { $kitRoots.Add($guess) }
    }

    foreach ($root in ($kitRoots | Select-Object -Unique)) {
        foreach ($arch in @('amd64', 'arm64', 'x86')) {
            $candidate = Join-Path $root "Assessment and Deployment Kit\Deployment Tools\$arch\Oscdimg\oscdimg.exe"
            if (Test-Path -LiteralPath $candidate) { return (Resolve-Path -LiteralPath $candidate).ProviderPath }
        }
    }
    return $null
}

function New-IsoWithOscdimg {
    param([string] $Exe, [string] $SourceDir, [string] $IsoPath, [string] $Label)

    # -u1 writes both an ISO 9660 file system with 8.3 names and a UDF one with the real names.
    # Long names matter: 'autounattend.xml' does not survive 8.3, and a Setup that cannot see
    # that name behaves exactly as though no answer file were attached.
    $logPath = [System.IO.Path]::ChangeExtension($IsoPath, '.oscdimg.log')
    # oscdimg prints its progress ("0% complete") on stderr, so under Windows PowerShell 5.1 this
    # line died on the tool's own first progress report until it went through Invoke-NativeCommand.
    # Everything it prints still lands in the log, stdout and stderr together, as it did with *>.
    Invoke-NativeCommand { & $Exe '-u1' '-udfver102' ('-l' + $Label) $SourceDir $IsoPath 2>&1 } |
        Out-File -LiteralPath $logPath
    if ($LASTEXITCODE -ne 0) {
        throw "oscdimg exited $LASTEXITCODE. Its output is in $logPath."
    }
}

function New-IsoWithImapi {
    param([string] $SourceDir, [string] $IsoPath, [string] $Label)

    if (-not ('OutlookAI.Testbed.IsoStreamWriter' -as [type])) {
        # Deliberately not /unsafe: the block count comes back through an unmanaged int that a
        # pinned pointer would normally supply, and Marshal does the same job without needing a
        # compiler option that Windows PowerShell and PowerShell 7 spell differently.
        Add-Type -TypeDefinition @'
using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;

namespace OutlookAI.Testbed
{
    public static class IsoStreamWriter
    {
        public static void Write(string path, object imageStream, int blockSize, int totalBlocks)
        {
            IStream source = imageStream as IStream;
            if (source == null) { throw new ArgumentException("The image result is not an IStream.", "imageStream"); }
            IntPtr read = Marshal.AllocCoTaskMem(sizeof(int));
            try
            {
                byte[] buffer = new byte[blockSize * 512];
                using (FileStream target = File.Open(path, FileMode.Create, FileAccess.Write))
                {
                    while (true)
                    {
                        source.Read(buffer, buffer.Length, read);
                        int got = Marshal.ReadInt32(read);
                        if (got <= 0) { break; }
                        target.Write(buffer, 0, got);
                    }
                    if (target.Length != (long)totalBlocks * blockSize) { throw new IOException("The image broke off at " + target.Length + " bytes."); }
                }
            }
            finally { Marshal.FreeCoTaskMem(read); }
        }
    }
}
'@
    }

    $image = New-Object -ComObject 'IMAPI2FS.MsftFileSystemImage'
    try {
        # Its own limit is a CD's 700 MB; 0 takes the limit away, for an Office image.
        $image.FreeMediaBlocks = 0
        # 1 = ISO 9660, 2 = Joliet, 4 = UDF. All three, for the same long-name reason as -u1.
        $image.FileSystemsToCreate = 7
        $image.VolumeName = $Label
        $image.Root.AddTree($SourceDir, $false)
        $result = $image.CreateResultImage()
        [OutlookAI.Testbed.IsoStreamWriter]::Write($IsoPath, $result.ImageStream, $result.BlockSize, $result.TotalBlocks)
    }
    finally {
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($image)
    }
}

# A disc image of what $SourceDir holds, and the name of what built it. oscdimg, of the Windows ADK, when
# the PC has it, else IMAPI2FS, which every Windows has. Nothing is left at $IsoPath when it fails.
function New-DiscImage {
    param(
        [Parameter(Mandatory = $true)] [string] $SourceDir,
        [Parameter(Mandatory = $true)] [string] $IsoPath,
        [Parameter(Mandatory = $true)] [string] $Label,
        [ValidateSet('Auto', 'Oscdimg', 'Imapi')] [string] $Builder = 'Auto',
        [string] $OscdimgPath
    )
    $oscdimg = $null
    if ($Builder -ne 'Imapi') { $oscdimg = Find-Oscdimg -Explicit $OscdimgPath }
    if ($Builder -eq 'Oscdimg' -and -not $oscdimg) {
        throw 'oscdimg.exe was not found. It comes with the Deployment Tools of the Windows ADK; name it with -OscdimgPath, or let Windows'' own IMAPI2FS build the image.'
    }
    try {
        if ($oscdimg) {
            New-IsoWithOscdimg -Exe $oscdimg -SourceDir $SourceDir -IsoPath $IsoPath -Label $Label
            $used = "oscdimg ($oscdimg)"
        }
        else {
            New-IsoWithImapi -SourceDir $SourceDir -IsoPath $IsoPath -Label $Label
            $used = 'IMAPI2FS, Windows'' own'
        }
        # Looked at rather than assumed: a broken answer volume shows as an ordinary interactive Setup, with
        # nothing to say why. The volume descriptor stands at sector 16, a type byte and then 'CD001'.
        $stream = [System.IO.File]::OpenRead($IsoPath)
        try {
            $buffer = New-Object byte[] 5
            [void]$stream.Seek(0x8001, [System.IO.SeekOrigin]::Begin)
            [void]$stream.Read($buffer, 0, 5)
            if ([System.Text.Encoding]::ASCII.GetString($buffer) -ne 'CD001') { throw "The image $used built has no ISO 9660 volume at sector 16." }
        }
        finally { $stream.Dispose() }
    }
    catch {
        if (Test-Path -LiteralPath $IsoPath) { Remove-Item -LiteralPath $IsoPath -Force }
        throw
    }
    return $used
}
