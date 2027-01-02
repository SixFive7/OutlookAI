# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    Publishes the MCP server and the remediation tools on the host and zips them for a guest.

.DESCRIPTION
    A new guest has no .NET until Testbed/README.md section 1 step 8b, and its corpus is built before
    that. So both are published self-contained, for win-x64:

      McpServer.zip -> C:\OutlookAI-Q5\server\   the MCP server and its COM host, which the guest's
                                                 signature scripts talk to.
      Tools.zip     -> C:\OutlookAI-Q5\tools\    OutlookAI.RemediationTools, which has every
                                                 corpus-* verb.

    With the runtime inside, a guest needs no .NET installed and no network for it, and the payload does
    not depend on a runtime the guest happens to have. x64 is needed: both projects set PlatformTarget
    x64, and the index search uses the Search.CollatorDSO OLE DB provider.

    The tests do not run this server. They start the one built beside the suite when the guest builds it
    (step 8b), whose path the build writes into the test assembly.

    It only builds on the host and takes no -VMName. The next command, Copy-ToGuest.ps1, names the guest;
    one payload serves both Outlook guests.

.PARAMETER RepoRoot
    Repository root. Defaults to two levels above this script. The working tree is published as it is,
    uncommitted changes included.

.PARAMETER OutDir
    Where the two zips land. Default: .work/testbed-payload under the repository root, which git ignores.
    The script empties its folder staging, so one outside .work that already holds that is refused.

.PARAMETER Configuration
    Release by default. Measure nothing with a Debug payload.

.PARAMETER SkipBuild
    Zip what an earlier run staged, without publishing again.

.EXAMPLE
    pwsh -File Testbed/host/Publish-GuestPayload.ps1
    pwsh -File Testbed/host/Copy-ToGuest.ps1 -VMName OutlookAI-Indexed -Path .work\testbed-payload\McpServer.zip,.work\testbed-payload\Tools.zip -Destination C:\OutlookAI-Q5
#>
[CmdletBinding()]
param(
    [string] $RepoRoot,
    [string] $OutDir,
    [ValidateSet('Release', 'Debug')] [string] $Configuration = 'Release',
    [switch] $SkipBuild
)
# Set here and not in param(): Windows PowerShell 5.1 leaves $PSScriptRoot empty while it evaluates
# param() defaults under -File, and the script would throw before it starts.
if (-not $PSBoundParameters.ContainsKey('RepoRoot')) { $RepoRoot = (Split-Path -Parent (Split-Path -Parent $PSScriptRoot)) }

$ErrorActionPreference = 'Stop'
if (Test-Path Variable:\PSNativeCommandUseErrorActionPreference) {
    $PSNativeCommandUseErrorActionPreference = $false
}

# The helpers the scripts share: Invoke-NativeCommand, through which every program is called, so that
# Windows PowerShell 5.1 does not end the script on a program's first line on stderr.
. (Join-Path $PSScriptRoot '..\guest\ScriptHelpers.ps1')

if (-not $OutDir) { $OutDir = Join-Path $RepoRoot '.work\testbed-payload' }

$payloads = @(
    @{ Zip = 'McpServer.zip'; Project = 'McpServer\OutlookAI.McpServer\OutlookAI.McpServer.csproj';           Guest = 'C:\OutlookAI-Q5\server' }
    @{ Zip = 'Tools.zip';     Project = 'McpServer\OutlookAI.RemediationTools\OutlookAI.RemediationTools.csproj'; Guest = 'C:\OutlookAI-Q5\tools'  }
)

$staging = Join-Path $OutDir 'staging'
$refusal = Get-BuildFolderRefusal $OutDir @('staging')
if ($refusal -and -not $SkipBuild) { throw "REFUSING: $refusal" }
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null

foreach ($p in $payloads) {
    $proj = Join-Path $RepoRoot $p.Project
    if (-not (Test-Path -LiteralPath $proj)) { throw "Project not found: $proj" }

    $dest = Join-Path $staging ([IO.Path]::GetFileNameWithoutExtension($p.Zip))
    $zip = Join-Path $OutDir $p.Zip

    if (-not $SkipBuild) {
        if (Test-Path -LiteralPath $dest) { Remove-Item -LiteralPath $dest -Recurse -Force }
        Write-Host "Publishing $($p.Project) -> $dest"
        # To a file and not through a pipe: a publish that starts children of its own can hold the pipe
        # open long after it has finished.
        $log = Join-Path $OutDir ("publish-" + [IO.Path]::GetFileNameWithoutExtension($p.Zip) + ".log")
        # No -p:AppHostDotNetSearch or -p:AppHostRelativeDotNet on this line: a property on the command
        # line reaches the COM host's project too, and the publish then leaves OutlookAI.ComHost.exe out.
        # Neither is needed: McpServer/Directory.Build.props sets the installed server's runtime search
        # only for a server that is not self-contained, so this copy looks beside itself first.
        # Tools/Checks/check-pinned-constants.ps1 refuses both.
        Invoke-NativeCommand { & dotnet publish $proj -c $Configuration -f net11.0-windows -r win-x64 --self-contained true -o $dest 2>&1 } |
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
Write-Host 'Copy in - one machine at a time, and say which (Testbed/README.md section 4a):'
Write-Host "  pwsh -File Testbed/host/Copy-ToGuest.ps1 -VMName <guest> -Path $(Join-Path $OutDir 'McpServer.zip'),$(Join-Path $OutDir 'Tools.zip') -Destination C:\OutlookAI-Q5"
Write-Host 'On the guest, in an ELEVATED shell (PowerShell Direct is fine - no COM here):'
Write-Host '  Expand-Archive C:\OutlookAI-Q5\McpServer.zip -DestinationPath C:\OutlookAI-Q5\server -Force'
Write-Host '  Expand-Archive C:\OutlookAI-Q5\Tools.zip     -DestinationPath C:\OutlookAI-Q5\tools  -Force'
Write-Host 'Anything that then TOUCHES OUTLOOK must go through Testbed/guest/Register-InteractiveTask.ps1.'
