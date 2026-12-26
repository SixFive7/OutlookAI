#Requires -Version 5.1
<#
.SYNOPSIS
    Publishes the MCP server and the remediation tools on the HOST and zips them for the guest.

.DESCRIPTION
    THE GUEST HAS A .NET RUNTIME AND NO SDK. Nothing can be compiled there. That single fact is
    why this script exists and why the guest's working directory holds `McpServer.zip` and
    `Tools.zip` rather than a clone.

    Two payloads, because they are used at different times by different things:

      McpServer.zip -> C:\OutlookAI-Q5\server\   the MCP server plus its COM host child. The
                                                 measurement driver talks raw stdio to it.
      Tools.zip     -> C:\OutlookAI-Q5\tools\    OutlookAI.RemediationTools, which is every
                                                 corpus-* verb.

    SELF-CONTAINED, changed 2026-09-15. This used to publish framework-dependent, on the
    reasoning that "the guest already has the matching runtime (10.0.10) and a self-contained
    publish would triple the copy for nothing". That was true of the hand-built guest and is
    false of the ones the answer file builds: they get Windows and Office and nothing else, so
    the first corpus build on a fresh guest died with "You must install .NET to run this
    application."

    Self-contained is the better answer rather than merely the quicker one. Installing a runtime
    would add a precondition to MEDIA.md, a download, and a reason to connect a guest that is
    deliberately kept off the network - to save disk that this host has 367 GB of. It also makes
    the payload independent of whatever runtime a future guest happens to carry, which is one
    fewer thing that can silently drift between the two guests.

    x64 is pinned explicitly below for the same reason it was always required.

    x64 is not optional. Both projects set PlatformTarget x64, and the index tier reads the
    Search.CollatorDSO OLE DB provider, which has no 32-bit story in this arrangement.

    WHAT THIS DOES NOT SOLVE. Tier-3 tests find the server through
    AssemblyMetadata("McpServerExePath"), baked in at test-build time and pointing inside the
    repository's bin tree. This script stages a DIFFERENT path. The guest cannot run `dotnet
    test` at all today, so the question has not had to be answered - see Testbed/README.md
    question 12.

.PARAMETER OutDir
    Where the two zips land. Default: .work/testbed-payload under the repository root, which is
    gitignored.

.PARAMETER Configuration
    Release by default. A Debug payload is fine for diagnosis but do not measure with one.

.PARAMETER Framework
    The target framework to publish for: this repository's own. host/Invoke-LiveTierOnGuest.ps1 -ReleasedServer
    names an older one when it publishes a released version, whose projects target it.

.PARAMETER Only
    One of the two payloads: McpServer or Tools. Both without it.

.PARAMETER SkipBuild
    Zip whatever a previous run already staged, without publishing again.

.NOTES
    THIS SCRIPT TAKES NO -VMName, AND THAT IS CORRECT. It only builds on the host; nothing here
    touches a guest. The naming of a guest happens in the next command, Copy-ToGuest.ps1, where
    -VMName is mandatory - FOUR MACHINES COEXIST (OutlookAI-Indexed, OutlookAI-Unindexed, OutlookAI-Build
    and OutlookAI-Exchange) and a default that silently picks one of four is the exact shape of
    mistake this testbed keeps making. One payload serves both Outlook guests; each copy-in says
    which machine it is for.

.EXAMPLE
    pwsh -File Testbed/host/Publish-GuestPayload.ps1
    pwsh -File Testbed/host/Copy-ToGuest.ps1 -VMName OutlookAI-Indexed -Path .work/testbed-payload/McpServer.zip -Destination C:\OutlookAI-Q5\McpServer.zip
#>
[CmdletBinding()]
param(
    [string] $RepoRoot,
    [string] $OutDir,
    [ValidateSet('Release', 'Debug')] [string] $Configuration = 'Release',
    [ValidatePattern('^net[0-9]+\.[0-9]+(-windows[0-9.]*)?$')] [string] $Framework = 'net11.0-windows',
    [ValidateSet('McpServer', 'Tools')] [string] $Only,
    [switch] $SkipBuild
)
# Defaults that need $PSScriptRoot are set HERE, not in param(). Windows PowerShell 5.1 leaves
# $PSScriptRoot empty while param() defaults are evaluated under -File, so a default built from
# it threw before the script ran. Measured 2026-09-24; this repository targets 5.1 (Q78).
if (-not $PSBoundParameters.ContainsKey('RepoRoot')) { $RepoRoot = (Split-Path -Parent (Split-Path -Parent $PSScriptRoot)) }

$ErrorActionPreference = 'Stop'
if (Test-Path Variable:\PSNativeCommandUseErrorActionPreference) {
    $PSNativeCommandUseErrorActionPreference = $false
}

# Every program call goes through Invoke-NativeCommand, so that Windows PowerShell 5.1 cannot end
# the script on a program's first stderr line (Q78). It is one of the helpers the scripts share,
# dot-sourced from Testbed/guest/ScriptHelpers.ps1 (Q166 (b), decision 215 (a)), which says why.
. (Join-Path $PSScriptRoot '..\guest\ScriptHelpers.ps1')

if (-not $OutDir) { $OutDir = Join-Path $RepoRoot '.work\testbed-payload' }

$payloads = @(
    @{ Zip = 'McpServer.zip'; Project = 'McpServer\OutlookAI.McpServer\OutlookAI.McpServer.csproj';           Guest = 'C:\OutlookAI-Q5\server' }
    @{ Zip = 'Tools.zip';     Project = 'McpServer\OutlookAI.RemediationTools\OutlookAI.RemediationTools.csproj'; Guest = 'C:\OutlookAI-Q5\tools'  }
)

if ($Only) { $payloads = @($payloads | Where-Object { $_.Zip -eq "$Only.zip" }) }

$staging = Join-Path $OutDir 'staging'
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null

foreach ($p in $payloads) {
    $proj = Join-Path $RepoRoot $p.Project
    if (-not (Test-Path -LiteralPath $proj)) { throw "Project not found: $proj" }

    $dest = Join-Path $staging ([IO.Path]::GetFileNameWithoutExtension($p.Zip))
    $zip = Join-Path $OutDir $p.Zip

    if (-not $SkipBuild) {
        if (Test-Path -LiteralPath $dest) { Remove-Item -LiteralPath $dest -Recurse -Force }
        Write-Host "Publishing $($p.Project) -> $dest"
        # Output is captured rather than streamed: a publish that spawns its own children can
        # otherwise hold the pipe open long after it has finished. Stdout and stderr both land in
        # the log, as they did with *>; Invoke-NativeCommand is what lets a warning on stderr do
        # that under Windows PowerShell 5.1 instead of ending the script.
        $log = Join-Path $OutDir ("publish-" + [IO.Path]::GetFileNameWithoutExtension($p.Zip) + ".log")
        # No -p:AppHostDotNetSearch or -p:AppHostRelativeDotNet on this line (2026-11-20).
        # McpServer/Directory.Build.props sets the installed server's runtime search only when the
        # server is not published self-contained, so this copy's apphost keeps the default search,
        # which looks beside itself first. Either property on this command line reaches the COM host's
        # project too, and the publish then leaves OutlookAI.ComHost.exe out (measured 2026-11-20);
        # Tools/Checks/check-pinned-constants.ps1 (8) refuses both.
        Invoke-NativeCommand { & dotnet publish $proj -c $Configuration -f $Framework -r win-x64 --self-contained true -o $dest 2>&1 } |
            Out-File -LiteralPath $log
        if ($LASTEXITCODE -ne 0) {
            Write-Host (Get-Content -LiteralPath $log -Tail 40 | Out-String)
            throw "dotnet publish failed for $($p.Project) (exit $LASTEXITCODE). Full log: $log"
        }
    }

    if (-not (Test-Path -LiteralPath $dest)) { throw "Nothing staged at $dest (did you pass -SkipBuild without a previous run?)" }

    if (Test-Path -LiteralPath $zip) { Remove-Item -LiteralPath $zip -Force }
    Compress-Archive -Path (Join-Path $dest '*') -DestinationPath $zip
    $size = [math]::Round((Get-Item -LiteralPath $zip).Length / 1MB, 1)
    Write-Host "  $($p.Zip)  $size MB  -> expand on the guest into $($p.Guest)"
}

Write-Host ''
Write-Host "Payloads in $OutDir"
Write-Host 'On the guest, in an ELEVATED shell (PowerShell Direct is fine - no COM here):'
Write-Host '  Expand-Archive C:\OutlookAI-Q5\McpServer.zip -DestinationPath C:\OutlookAI-Q5\server -Force'
Write-Host '  Expand-Archive C:\OutlookAI-Q5\Tools.zip     -DestinationPath C:\OutlookAI-Q5\tools  -Force'
Write-Host 'Anything that then TOUCHES OUTLOOK must go through Testbed/guest/Register-InteractiveTask.ps1.'
