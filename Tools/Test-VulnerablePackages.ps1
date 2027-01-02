# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    Fails when a NuGet package the MCP server's projects use - directly or through another package -
    has a known vulnerability, or when Microsoft has released a security update of .NET after the
    runtime this checkout pins for the mail server.

.DESCRIPTION
    Tools/Publish-Release.ps1 runs it before every release and refuses to release on anything but
    exit 0. It needs the internet and the .NET SDK.

    The packages: `dotnet list package --vulnerable --include-transitive`, read as JSON, for every
    *.csproj in McpServer\ and the folders directly under it - what ships, and the test and tool
    projects, which run on the test VMs against real mailboxes. The command restores a project before
    it lists it, so nothing needs building first. The advisories come from nuget.org, which serves the
    GitHub Advisory Database. The add-in is not in it: its project names no package, and the library
    of its own that it references, OutlookAI.Core.AddIn, is checked here.

    The runtime: setup and the add-in put one version of Microsoft's .NET runtime beside the mail
    server, and Windows Update never touches that private copy. So a security release of .NET reaches
    nobody until the pinned version moves and OutlookAI is released. Microsoft's release metadata for
    the channel names every release, its runtime and whether it is a security release; one newer than
    the pinned one is a finding. Once Microsoft's support of the channel has ended, no security release
    of it comes any more, so the list says nothing then, and the channel itself has to move. To move the
    pin, change the version in
    McpServer/OutlookAI.Core.AddIn/ServerDotnetRuntime.cs and the package's length and SHA-512 in
    McpServer/OutlookAI.RuntimeSetup/PrivateRuntime.cs.

    A run that could not ask is not a pass. `dotnet list package` exits 0 when it finds a vulnerable
    package, so only its JSON counts, and it says nothing at all when no source it asked publishes
    advisories. So a non-zero exit, output that is not its JSON, a project missing from it, or a
    source list without nuget.org is "not checked", never "clean".

    Exit codes: 0 no known vulnerability; 1 at least one vulnerable package, or a security release of
    the runtime after the pinned one; 3 not checked - the network, the restore, no nuget.org, no
    answer about the runtime, or one that is out of support; 4 refused.

.PARAMETER RepoRoot
    Repository root. Defaults to the folder above this script's.

.PARAMETER OutDir
    Where the per-project output lands. Default .work\vulnerable-packages\<time> under the
    repository root, claimed so that a second check started in the same second gets <time>-2.

.PARAMETER SelfTest
    Run the pure decisions against synthetic inputs and exit. No network, no dotnet.

.EXAMPLE
    pwsh -File Tools/Test-VulnerablePackages.ps1
    pwsh -File Tools/Test-VulnerablePackages.ps1 -SelfTest
#>
[CmdletBinding()]
param(
    [string] $RepoRoot,
    [string] $OutDir,
    [switch] $SelfTest
)

$ErrorActionPreference = 'Stop'
if (Test-Path Variable:\PSNativeCommandUseErrorActionPreference) {
    $PSNativeCommandUseErrorActionPreference = $false
}

# Here, not in param(): Windows PowerShell 5.1 leaves $PSScriptRoot empty while param() defaults are
# evaluated under -File.
if (-not $RepoRoot) { $RepoRoot = Split-Path -Parent $PSScriptRoot }

# The one source here that publishes advisories. Without it in the list, silence means nothing.
$AdvisorySource = 'https://api.nuget.org/v3/index.json'
$ProjectRoot = 'McpServer'
$ListTimeoutMinutes = 10

# The .NET runtime setup fetches for the mail server, and Microsoft's list of the releases of its channel.
$RuntimePinFile = 'McpServer\OutlookAI.Core.AddIn\ServerDotnetRuntime.cs'
$RuntimeReleases = 'https://builds.dotnet.microsoft.com/dotnet/release-metadata/{0}/releases.json'

# Invoke-Logged runs a program with its output going straight to files, and a deadline.
. (Join-Path $PSScriptRoot '..\Testbed\guest\ScriptHelpers.ps1')

# =============================================================================================
# Pure decisions: what -SelfTest checks.
# =============================================================================================

# The answer of `dotnet list package` about the project at -ProjectPath, read. Problem is set when the
# output cannot be trusted as an answer about it; Findings lists every vulnerable package, top-level and
# transitive, once per framework and advisory.
function Read-VulnerabilityReport {
    param([string] $Json, [string] $ExpectedSource, [string] $ProjectPath)
    $result = [pscustomobject]@{ Findings = @(); Problem = $null }
    if ([string]::IsNullOrWhiteSpace($Json)) { $result.Problem = 'no output at all'; return $result }
    try { $doc = $Json | ConvertFrom-Json } catch { $result.Problem = 'the output is not the JSON report'; return $result }
    $named = @($doc.projects | Where-Object { $null -ne $_ -and ([string]$_.path).Replace('/', '\') -eq $ProjectPath })
    if ($named.Count -eq 0) { $result.Problem = 'the report does not name this project'; return $result }
    $sources = @($doc.sources | ForEach-Object { ([string]$_).TrimEnd('/') })
    if ($sources -notcontains $ExpectedSource.TrimEnd('/')) {
        $result.Problem = "nuget.org ($ExpectedSource) was not among the sources asked ($($sources -join ', ')), and it is the one that publishes advisories - silence from the others proves nothing"
        return $result
    }
    $findings = @()
    foreach ($project in $named) {
        foreach ($fw in @($project.frameworks)) {
            if ($null -eq $fw) { continue }
            foreach ($kind in @('topLevelPackages', 'transitivePackages')) {
                foreach ($pkg in @($fw.$kind)) {
                    if ($null -eq $pkg) { continue }
                    foreach ($v in @($pkg.vulnerabilities)) {
                        if ($null -eq $v) { continue }
                        $findings += [pscustomobject]@{
                            Project = [System.IO.Path]::GetFileNameWithoutExtension([string]$project.path)
                            Framework = [string]$fw.framework; Package = [string]$pkg.id; Version = [string]$pkg.resolvedVersion
                            Transitive = ($kind -eq 'transitivePackages'); Severity = [string]$v.severity; Advisory = [string]$v.advisoryurl
                        }
                    }
                }
            }
        }
    }
    $result.Findings = $findings
    return $result
}

function Format-VulnerablePackage {
    param($Finding)
    $how = 'direct'
    if ($Finding.Transitive) { $how = 'transitive' }
    return "$($Finding.Package) $($Finding.Version) ($how, $($Finding.Project) $($Finding.Framework)) - $($Finding.Severity): $($Finding.Advisory)"
}

# The version ServerDotnetRuntime.cs pins, as text, or an empty string.
function Get-PinnedRuntime([string] $Source) {
    return [regex]::Match($Source, 'const string Version = "(\d+\.\d+\.\d+)"').Groups[1].Value
}

# Microsoft's release metadata against the pinned runtime. Problem is set when the list is no answer
# about it, which it also is without the day on which the channel's support ends, and once that day is past
# on -Today (yyyy-MM-dd); Newer holds a sentence for each security release after the pinned one.
function Read-RuntimeReleases([string] $Json, [string] $Pinned, [string] $Today) {
    $result = [pscustomobject]@{ Newer = @(); Problem = $null }
    try { $doc = $Json | ConvertFrom-Json } catch { $doc = $null }
    if ($null -eq $doc -or $null -eq $doc.releases) { $result.Problem = 'the answer is not Microsoft''s release metadata'; return $result }
    $known = $false
    foreach ($release in @($doc.releases)) {
        # A preview's version has more to it than three numbers, and comes before every release.
        $version = [string]$release.runtime.version
        if ($version -notmatch '^\d+\.\d+\.\d+$') { continue }
        if ($version -eq $Pinned) { $known = $true }
        if ([version]$version -gt [version]$Pinned -and $release.security) {
            $result.Newer += ".NET runtime $Pinned is pinned, and $version ($($release.'release-date')) is a security release after it: $((@($release.'cve-list') | ForEach-Object { $_.'cve-id' }) -join ', ')"
        }
    }
    $ends = [string]$doc.'eol-date'
    $lastDay = [DateTime]::MinValue
    if (-not $known) { $result.Problem = "Microsoft's release metadata does not name the pinned runtime $Pinned" }
    elseif (-not [DateTime]::TryParseExact($ends, 'yyyy-MM-dd', [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::None, [ref]$lastDay)) {
        $result.Problem = "Microsoft's release metadata does not say until which day .NET $($doc.'channel-version') is supported (eol-date '$ends')"
    }
    elseif ([string]::CompareOrdinal($ends, $Today) -lt 0) {
        $result.Problem = "Microsoft's support of .NET $($doc.'channel-version') ended on $ends, and no security release of it comes any more: pin a runtime of a version that is supported"
    }
    return $result
}

# =============================================================================================
# The run's folder.
# =============================================================================================

# Where a run writes when no -OutDir names a folder: .work\vulnerable-packages\<time> under the
# repository. New-RunDirectory claims it, so that a second check started in the same second gets
# <time>-2 and never the first one's folder and logs. Returns the folder's path.
function New-DefaultOutDir {
    param([Parameter(Mandatory = $true)] [string] $Root, [Parameter(Mandatory = $true)] [DateTime] $When)
    $runId = $When.ToString('yyyyMMdd-HHmmss', [System.Globalization.CultureInfo]::InvariantCulture)
    return (New-RunDirectory -Parent (Join-Path $Root '.work\vulnerable-packages') -RunId $runId).Path
}

# =============================================================================================
# SELF-TEST
# =============================================================================================
function Invoke-SelfTest {
    Start-SelfTest

    Write-Host "Tools/Test-VulnerablePackages.ps1 -SelfTest under PowerShell $($PSVersionTable.PSVersion) ($($PSVersionTable.PSEdition)). No network, no dotnet."
    Write-Host ''
    Write-Host '== the report, read =='
    # The shape the .NET SDK prints for a project on Newtonsoft.Json 12.0.1, with a made-up transitive
    # package added in the same shape.
    $vulnerable = @'
{"version":1,"parameters":"--vulnerable --include-transitive","sources":["https://api.nuget.org/v3/index.json","C:/Program Files (x86)/Microsoft SDKs/NuGetPackages/"],
 "projects":[{"path":"C:/r/McpServer/A/A.csproj","frameworks":[{"framework":"net10.0",
  "topLevelPackages":[{"id":"Newtonsoft.Json","requestedVersion":"12.0.1","resolvedVersion":"12.0.1","vulnerabilities":[{"severity":"High","advisoryurl":"https://github.com/advisories/GHSA-5crp-9r3c-p9vr"}]}],
  "transitivePackages":[{"id":"Example.Transitive","resolvedVersion":"1.0.0","vulnerabilities":[{"severity":"High","advisoryurl":"https://example.invalid/advisory-1"},{"severity":"Moderate","advisoryurl":"https://example.invalid/advisory-2"}]}]}]}]}
'@
    $projectA = 'C:\r\McpServer\A\A.csproj'
    $r = Read-VulnerabilityReport -Json $vulnerable -ExpectedSource $AdvisorySource -ProjectPath $projectA
    Assert-SelfTestEqual 'a report with vulnerable packages is an answer' '' ([string]$r.Problem)
    Assert-SelfTestEqual 'every advisory of every package is a finding' 3 @($r.Findings).Count
    Assert-SelfTestEqual 'a direct package is named as such' 'Newtonsoft.Json 12.0.1 (direct, A net10.0) - High: https://github.com/advisories/GHSA-5crp-9r3c-p9vr' (Format-VulnerablePackage $r.Findings[0])
    Assert-SelfTestEqual 'a transitive one too' $true ($r.Findings[1].Transitive -and $r.Findings[1].Package -ceq 'Example.Transitive')
    $clean = '{"version":1,"parameters":"--vulnerable --include-transitive","sources":["https://api.nuget.org/v3/index.json"],"projects":[{"path":"C:/r/McpServer/A/A.csproj"}]}'
    $r = Read-VulnerabilityReport -Json $clean -ExpectedSource $AdvisorySource -ProjectPath $projectA
    Assert-SelfTestEqual 'a project with no vulnerable package is clean' $true ($null -eq $r.Problem -and @($r.Findings).Count -eq 0)
    Assert-SelfTestEqual 'a source with a trailing slash still counts' $true ($null -eq (Read-VulnerabilityReport -Json ($clean.Replace('index.json"', 'index.json/"')) -ExpectedSource $AdvisorySource -ProjectPath $projectA).Problem)

    Write-Host ''
    Write-Host '== a run that could not ask is not a pass =='
    Assert-SelfTestEqual 'no output is not checked' 'no output at all' (Read-VulnerabilityReport -Json '' -ExpectedSource $AdvisorySource -ProjectPath $projectA).Problem
    Assert-SelfTestEqual 'the error text an unreachable source prints is not checked' 'the output is not the JSON report' (Read-VulnerabilityReport -Json "error: Unable to load the service index for source https://nuget.invalid/v3/index.json." -ExpectedSource $AdvisorySource -ProjectPath $projectA).Problem
    Assert-SelfTestEqual 'a report naming no project is not checked' 'the report does not name this project' (Read-VulnerabilityReport -Json '{"sources":["https://api.nuget.org/v3/index.json"],"projects":[]}' -ExpectedSource $AdvisorySource -ProjectPath $projectA).Problem
    Assert-SelfTestEqual 'nor is one about another project, however clean' 'the report does not name this project' (Read-VulnerabilityReport -Json $clean -ExpectedSource $AdvisorySource -ProjectPath 'C:\r\McpServer\B\B.csproj').Problem
    Assert-SelfTestEqual 'nor one about a project without a name' 'the report does not name this project' (Read-VulnerabilityReport -Json '{"sources":["https://api.nuget.org/v3/index.json"],"projects":[{}]}' -ExpectedSource $AdvisorySource -ProjectPath $projectA).Problem
    $offline = '{"version":1,"sources":["C:/OutlookAI-Q5/nuget-offline"],"projects":[{"path":"C:/r/McpServer/A/A.csproj"}]}'
    Assert-SelfTestEqual 'silence from a feed that publishes no advisories is not checked' $true ([string](Read-VulnerabilityReport -Json $offline -ExpectedSource $AdvisorySource -ProjectPath $projectA).Problem).Contains('proves nothing')

    Write-Host ''
    Write-Host '== the run''s folder is claimed, never shared (New-RunDirectory, shared from ScriptHelpers.ps1) =='
    $scratch = Join-Path ([System.IO.Path]::GetTempPath()) ('vulnerable-packages-selftest-' + [guid]::NewGuid().ToString('N'))
    try {
        $when = New-Object DateTime 2026, 11, 20, 10, 15, 0
        $first = New-DefaultOutDir -Root $scratch -When $when
        $second = New-DefaultOutDir -Root $scratch -When $when
        $parent = Join-Path $scratch '.work\vulnerable-packages'
        Assert-SelfTestEqual 'a run that names no folder gets .work\vulnerable-packages\<time>' '20261120-101500' (Split-Path -Leaf $first)
        Assert-SelfTestEqual 'a second run started in the same second gets a folder of its own, <time>-2' '20261120-101500-2' (Split-Path -Leaf $second)
        $made = @(Get-ChildItem -LiteralPath $parent -Directory -Force | ForEach-Object { $_.Name } | Sort-Object)
        Assert-SelfTestEqual 'both are made, side by side, and no claim is left behind' @('20261120-101500', '20261120-101500-2') $made
    }
    finally { Remove-Item -LiteralPath $scratch -Recurse -Force -ErrorAction SilentlyContinue }
    # The run's code only: what follows the -SelfTest dispatch, below this function.
    $mainCode = [System.IO.File]::ReadAllText($PSCommandPath)
    $mainCode = $mainCode.Substring($mainCode.LastIndexOf('if ($SelfTest) { exit (Invoke-SelfTest) }'))
    Assert-SelfTestEqual 'the run claims its folder with New-DefaultOutDir when -OutDir names none, and never names one by the second itself' $true ($mainCode.Contains('if (-not $OutDir) { $OutDir = New-DefaultOutDir -Root $RepoRoot -When (Get-Date) }') -and -not $mainCode.Contains('yyyyMMdd-HHmmss'))

    Write-Host ''
    Write-Host '== the pinned .NET runtime =='
    # The shape of Microsoft's release metadata, with made-up releases.
    $releases = @'
{"channel-version":"11.0","latest-release":"11.0.3","eol-date":"2028-11-14","releases":[
 {"release-date":"2027-02-09","release-version":"11.0.3","security":true,"cve-list":[{"cve-id":"CVE-2027-0003"},{"cve-id":"CVE-2027-0004"}],"runtime":{"version":"11.0.3"}},
 {"release-date":"2027-01-12","release-version":"11.0.2","security":false,"cve-list":[],"runtime":{"version":"11.0.2"}},
 {"release-date":"2026-12-08","release-version":"11.0.1","security":true,"cve-list":[{"cve-id":"CVE-2026-0001"}],"runtime":{"version":"11.0.1"}},
 {"release-date":"2026-10-25","release-version":"11.0.0-rc.3","security":true,"cve-list":[],"runtime":{"version":"11.0.0-rc.3.26522.148"}}]}
'@
    $r = Read-RuntimeReleases -Json $releases -Pinned '11.0.1' -Today '2027-03-01'
    Assert-SelfTestEqual 'a security release after the pinned one is a finding, a release that is none is not' @('.NET runtime 11.0.1 is pinned, and 11.0.3 (2027-02-09) is a security release after it: CVE-2027-0003, CVE-2027-0004') @($r.Newer)
    Assert-SelfTestEqual 'and the list is an answer' '' ([string]$r.Problem)
    $r = Read-RuntimeReleases -Json $releases -Pinned '11.0.3' -Today '2028-11-14'
    Assert-SelfTestEqual 'the newest one pinned is clean, up to the last day of the channel''s support' $true (@($r.Newer).Count -eq 0 -and $null -eq $r.Problem)
    Assert-SelfTestEqual 'and after that day it is not checked: nothing newer comes any more' $true ([string](Read-RuntimeReleases -Json $releases -Pinned '11.0.3' -Today '2028-11-15').Problem).StartsWith('Microsoft''s support of .NET 11.0 ended on 2028-11-14')
    foreach ($day in @('""', '"14-11-2028"', '"2028-02-30"', 'null')) {
        Assert-SelfTestEqual "nor is a list that gives $day as the end of support" $true ([string](Read-RuntimeReleases -Json ($releases.Replace('"2028-11-14"', $day)) -Pinned '11.0.3' -Today '2028-11-14').Problem).StartsWith('Microsoft''s release metadata does not say until which day .NET 11.0 is supported')
    }
    Assert-SelfTestEqual 'a list without the pinned one is not checked' 'Microsoft''s release metadata does not name the pinned runtime 11.0.9' (Read-RuntimeReleases -Json $releases -Pinned '11.0.9' -Today '2027-03-01').Problem
    foreach ($answer in @('', '<html>sign in</html>', '{"error":"no"}')) {
        Assert-SelfTestEqual "'$answer' is not checked" 'the answer is not Microsoft''s release metadata' (Read-RuntimeReleases -Json $answer -Pinned '11.0.1' -Today '2027-03-01').Problem
    }
    Assert-SelfTestEqual 'the pin is where this script reads it' $true ((Get-PinnedRuntime (Get-TypeSource (Join-Path $RepoRoot $RuntimePinFile))) -match '^\d+\.\d+\.\d+$')

    Write-Host ''
    Write-Host '== the repository =='
    $projects = @(Get-ChildItem -LiteralPath (Join-Path $RepoRoot $ProjectRoot) -Filter '*.csproj' -Recurse -Depth 1 -File)
    Assert-SelfTestEqual "there are projects under $ProjectRoot to check" $true ($projects.Count -gt 0)

    Write-Host ''
    Write-Host 'NOT COVERED HERE: that nuget.org and Microsoft answer and the projects restore - only a real run settles that.'
    return (Complete-SelfTest)
}

# =============================================================================================
# The run.
# =============================================================================================
if ($SelfTest) { exit (Invoke-SelfTest) }

# From PowerShell's own folder: .NET would take the one the process started in.
$RepoRoot = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($RepoRoot)
if (-not $OutDir) { $OutDir = New-DefaultOutDir -Root $RepoRoot -When (Get-Date) }
$OutDir = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutDir)
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null
$env:DOTNET_CLI_TELEMETRY_OPTOUT = '1'
$dotnet = @(Get-Command dotnet.exe -CommandType Application -ErrorAction SilentlyContinue)
if ($dotnet.Count -eq 0) { Say 'REFUSED: dotnet.exe is not on PATH - the .NET SDK is a precondition (AGENTS.md).'; exit 4 }
$projects = @(Get-ChildItem -LiteralPath (Join-Path $RepoRoot $ProjectRoot) -Filter '*.csproj' -Recurse -Depth 1 -File | Sort-Object FullName)
if ($projects.Count -eq 0) { Say "REFUSED: no project under $ProjectRoot - a check of nothing proves nothing."; exit 4 }
Say "== Tools/Test-VulnerablePackages.ps1: $($projects.Count) project(s), advisories from nuget.org =="

$all = @()
$notChecked = @()
foreach ($proj in $projects) {
    $name = $proj.BaseName
    $r = Invoke-Logged -FilePath $dotnet[0].Source -ArgumentList @('list', ('"' + $proj.FullName + '"'), 'package', '--vulnerable', '--include-transitive', '--format', 'json') -LogStem (Join-Path $OutDir $name) -TimeoutMinutes $ListTimeoutMinutes
    $text = ''
    if (Test-Path -LiteralPath $r.Out) { $text = [System.IO.File]::ReadAllText($r.Out) }
    if ($r.TimedOut -or $r.ExitCode -ne 0) {
        $why = "dotnet list exit $($r.ExitCode), timed out: $($r.TimedOut)"
        $first = @(Get-Content -LiteralPath $r.Out, $r.Err -ErrorAction SilentlyContinue | Where-Object { $_ -match '\S' } | Select-Object -First 2)
        if ($first.Count -gt 0) { $why += ' - ' + ($first -join ' ') }
        $notChecked += "${name}: $why"
        Say "  NOT CHECKED  $name - $why"
        continue
    }
    $report = Read-VulnerabilityReport -Json $text -ExpectedSource $AdvisorySource -ProjectPath $proj.FullName
    if ($report.Problem) {
        $notChecked += "${name}: $($report.Problem)"
        Say "  NOT CHECKED  $name - $($report.Problem)"
        continue
    }
    $all += @($report.Findings)
    if (@($report.Findings).Count -eq 0) { Say "  clean        $name" }
    foreach ($f in @($report.Findings)) { Say "  VULNERABLE   $(Format-VulnerablePackage $f)" }
}

# The .NET runtime setup fetches.
$pinned = Get-PinnedRuntime (Get-TypeSource (Join-Path $RepoRoot $RuntimePinFile))
if (-not $pinned) { Say "REFUSED: $RuntimePinFile pins no .NET runtime this script can read."; exit 4 }
$runtimeAnswer = Join-Path $OutDir 'dotnet-releases.json'
$answer = ''
try {
    $ProgressPreference = 'SilentlyContinue'
    Invoke-WebRequest -Uri ($RuntimeReleases -f ($pinned -replace '\.\d+$', '')) -OutFile $runtimeAnswer -UseBasicParsing -TimeoutSec 100
    $answer = [System.IO.File]::ReadAllText($runtimeAnswer)
}
catch { Say "  $($_.Exception.Message)" }
$runtime = Read-RuntimeReleases -Json $answer -Pinned $pinned -Today ([DateTime]::UtcNow.ToString('yyyy-MM-dd', [System.Globalization.CultureInfo]::InvariantCulture))
foreach ($n in @($runtime.Newer)) { Say "  VULNERABLE   $n" }
if ($runtime.Problem) { $notChecked += ".NET runtime ${pinned}: $($runtime.Problem)"; Say "  NOT CHECKED  .NET runtime $pinned - $($runtime.Problem)" }
elseif (@($runtime.Newer).Count -eq 0) { Say "  clean        .NET runtime $pinned" }

$found = @($all | ForEach-Object { Format-VulnerablePackage $_ }) + @($runtime.Newer)
$lines = @("$($projects.Count) project(s) and the .NET runtime; $($found.Count) finding(s); $($notChecked.Count) not checked")
foreach ($f in $found) { $lines += "  VULNERABLE  $f" }
foreach ($n in $notChecked) { $lines += "  NOT CHECKED $n" }
Set-Content -LiteralPath (Join-Path $OutDir 'summary.txt') -Value $lines -Encoding ASCII
Say ''
if ($found.Count -gt 0) {
    Say "VULNERABLE: $($found.Count) finding(s) above. Update the package - or the one that brings it in - or move the pinned runtime, and run again. $OutDir\summary.txt"
    exit 1
}
if ($notChecked.Count -gt 0) {
    Say "NOT CHECKED: $($notChecked.Count) of them could not be asked about, and silence is not a pass. $OutDir\summary.txt"
    exit 3
}
Say "CLEAN: no known vulnerability in any package of $($projects.Count) project(s), and no security release of .NET after the pinned $pinned. $OutDir\summary.txt"
exit 0
