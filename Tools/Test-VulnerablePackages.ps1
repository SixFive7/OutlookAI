# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1
<#
    ============================================================================================
    WRITTEN AND FIRST RUN 2026-10-04 (Q125), ON THE MAINTAINER'S WORKSTATION, .NET SDK 10.0.401.
    ============================================================================================

    The six projects under McpServer\: clean, in 26 seconds. The same script pointed at a scratch
    repository whose one project took Newtonsoft.Json 12.0.1: exit 1, naming GHSA-5crp-9r3c-p9vr
    (High) - and `dotnet list package` itself exited 0 on that, which is why only the JSON counts.
    A project whose only source could not be reached: `dotnet list` exit 1 and plain-text errors,
    no JSON - read here as not checked.

.SYNOPSIS
    Fails when a NuGet package the MCP server's projects use - directly or through another package -
    has a known vulnerability: `dotnet list package --vulnerable --include-transitive` for every
    project under McpServer\, read as JSON. And when Microsoft has released a security update of the
    .NET runtime that setup fetches for the mail server since the version this checkout pins.

.DESCRIPTION
    WHY THIS EXISTS. Until 2026-10-03 GitHub's dependency review flagged a pull request that brought
    in a known-vulnerable package. It went with the CI ("No CI pipelines on github"), and the
    maintainer's answer to Q125 leaned towards this check as a release gate in its place.
    Tools/Publish-Release.ps1 runs it before every release and refuses to release on anything but
    exit 0.

    WHAT IT CHECKS. Every *.csproj under McpServer\ - the server, the COM host and Core that ship,
    and the test and tool projects that run on the test VMs against real mailboxes, as the review
    it replaces read every manifest. The add-in is not in it because it has no package of its own: an
    old-style project whose references are the .NET Framework's, Office's, and OutlookAI.Core's
    (Q167 (a)) - and the two packages it ships beside itself are Core's, checked here as Core's.
    `dotnet list package` restores a project before it lists it, so nothing needs
    building first; the advisories come from nuget.org, which serves the GitHub Advisory Database.

    THE PINNED .NET RUNTIME (2026-12-28). Setup and the add-in fetch one version of Microsoft's
    runtime, the one McpServer/OutlookAI.Core/AddIn/ServerDotnetRuntime.cs pins, and Windows Update
    never touches that private copy: a security release of .NET reaches nobody until the pin moves
    and OutlookAI is released. Nothing said so. Microsoft's release metadata for the channel names
    every release, its runtime and whether it is a security release; one newer than the pin is a
    finding like a vulnerable package. The three values to move are in PrivateRuntime.cs and there.

    A RUN THAT COULD NOT ASK IS NOT A PASS. The command exits 0 when it finds a vulnerable package -
    the JSON is the only verdict - and it says nothing at all when no source it asked publishes
    advisories. So a non-zero exit, output that is not its JSON, a project missing from it, or a
    source list without nuget.org is "not checked", never "clean".

    EXIT CODES: 0 no known vulnerability; 1 at least one vulnerable package, or a security release
    of the runtime after the pinned one; 3 not checked - the network, the restore, no nuget.org, or
    no answer about the runtime; 4 refused.

    WINDOWS POWERSHELL 5.1 AND POWERSHELL 7 BOTH. No ternary, no `??`, ASCII only.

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

# Defaults that need $PSScriptRoot are set HERE, not in param(): Windows PowerShell 5.1 leaves it
# empty while param() defaults are evaluated (Q78).
if (-not $RepoRoot) { $RepoRoot = Split-Path -Parent $PSScriptRoot }

# The one source here that publishes advisories. Without it in the list, silence means nothing.
$AdvisorySource = 'https://api.nuget.org/v3/index.json'
$ProjectRoot = 'McpServer'
$ListTimeoutMinutes = 10

# The .NET runtime setup fetches for the mail server, and Microsoft's list of the releases of its channel.
$RuntimePinFile = 'McpServer\OutlookAI.Core\AddIn\ServerDotnetRuntime.cs'
$RuntimeReleases = 'https://builds.dotnet.microsoft.com/dotnet/release-metadata/{0}/releases.json'

# A program with its output going STRAIGHT TO FILES and a deadline: Invoke-Logged, one of the helpers
# the scripts share, dot-sourced from Testbed/guest/ScriptHelpers.ps1 (Q166 (b), decision 215 (a)).
. (Join-Path $PSScriptRoot '..\Testbed\guest\ScriptHelpers.ps1')

# =============================================================================================
# PURE DECISIONS - everything -SelfTest checks
# =============================================================================================

# One project's `dotnet list package --vulnerable --include-transitive --format json`, read.
# Problem is set when the output cannot be trusted as an answer; Findings lists every vulnerable
# package, top-level and transitive, once per framework and advisory.
function Read-VulnerabilityReport {
    param([string] $Json, [string] $ExpectedSource)
    $result = [pscustomobject]@{ Findings = @(); Problem = $null; Projects = 0 }
    if ([string]::IsNullOrWhiteSpace($Json)) { $result.Problem = 'no output at all'; return $result }
    try { $doc = $Json | ConvertFrom-Json } catch { $result.Problem = 'the output is not the JSON report'; return $result }
    if ($null -eq $doc.projects) { $result.Problem = 'the report names no project'; return $result }
    $sources = @($doc.sources | ForEach-Object { ([string]$_).TrimEnd('/') })
    if ($sources -notcontains $ExpectedSource.TrimEnd('/')) {
        $result.Problem = "nuget.org ($ExpectedSource) was not among the sources asked ($($sources -join ', ')), and it is the one that publishes advisories - silence from the others proves nothing"
        return $result
    }
    $findings = @()
    foreach ($project in @($doc.projects)) {
        if ($null -eq $project) { continue }
        $result.Projects++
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
    if ($result.Projects -eq 0) { $result.Problem = 'the report names no project'; return $result }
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
# about it; Newer holds a sentence for each security release after it.
function Read-RuntimeReleases([string] $Json, [string] $Pinned) {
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
    if (-not $known) { $result.Problem = "Microsoft's release metadata does not name the pinned runtime $Pinned" }
    return $result
}

# =============================================================================================
# THE RUN'S FOLDER
# =============================================================================================

# Where a run writes when no -OutDir names a folder: .work\vulnerable-packages\<time> under the
# repository, claimed through New-RunDirectory (Testbed/guest/ScriptHelpers.ps1), so that two checks
# started in the same second get a folder each, <time> and then <time>-2. Until 2026-11-20 the folder was
# named for the second and made with New-Item -Force, which hands a second check the first one's folder
# and logs: the bug the test runners' results folders had until 2026-11-18. Returns the folder's path.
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
    # The shape SDK 10.0.401 printed on 2026-10-04 for a scratch project on Newtonsoft.Json 12.0.1,
    # with a made-up transitive package added in the same shape.
    $vulnerable = @'
{"version":1,"parameters":"--vulnerable --include-transitive","sources":["https://api.nuget.org/v3/index.json","C:/Program Files (x86)/Microsoft SDKs/NuGetPackages/"],
 "projects":[{"path":"C:/r/McpServer/A/A.csproj","frameworks":[{"framework":"net10.0",
  "topLevelPackages":[{"id":"Newtonsoft.Json","requestedVersion":"12.0.1","resolvedVersion":"12.0.1","vulnerabilities":[{"severity":"High","advisoryurl":"https://github.com/advisories/GHSA-5crp-9r3c-p9vr"}]}],
  "transitivePackages":[{"id":"Example.Transitive","resolvedVersion":"1.0.0","vulnerabilities":[{"severity":"High","advisoryurl":"https://example.invalid/advisory-1"},{"severity":"Moderate","advisoryurl":"https://example.invalid/advisory-2"}]}]}]}]}
'@
    $r = Read-VulnerabilityReport -Json $vulnerable -ExpectedSource $AdvisorySource
    Assert-SelfTestEqual 'a report with vulnerable packages is an answer' '' ([string]$r.Problem)
    Assert-SelfTestEqual 'every advisory of every package is a finding' 3 @($r.Findings).Count
    Assert-SelfTestEqual 'a direct package is named as such' 'Newtonsoft.Json 12.0.1 (direct, A net10.0) - High: https://github.com/advisories/GHSA-5crp-9r3c-p9vr' (Format-VulnerablePackage $r.Findings[0])
    Assert-SelfTestEqual 'a transitive one too' $true ($r.Findings[1].Transitive -and $r.Findings[1].Package -ceq 'Example.Transitive')
    $clean = '{"version":1,"parameters":"--vulnerable --include-transitive","sources":["https://api.nuget.org/v3/index.json"],"projects":[{"path":"C:/r/McpServer/A/A.csproj"}]}'
    $r = Read-VulnerabilityReport -Json $clean -ExpectedSource $AdvisorySource
    Assert-SelfTestEqual 'a project with no vulnerable package is clean' $true ($null -eq $r.Problem -and @($r.Findings).Count -eq 0 -and $r.Projects -eq 1)
    Assert-SelfTestEqual 'a source with a trailing slash still counts' $true ($null -eq (Read-VulnerabilityReport -Json ($clean.Replace('index.json"', 'index.json/"')) -ExpectedSource $AdvisorySource).Problem)

    Write-Host ''
    Write-Host '== a run that could not ask is not a pass =='
    Assert-SelfTestEqual 'no output is not checked' 'no output at all' (Read-VulnerabilityReport -Json '' -ExpectedSource $AdvisorySource).Problem
    Assert-SelfTestEqual 'the error text an unreachable source prints is not checked' 'the output is not the JSON report' (Read-VulnerabilityReport -Json "error: Unable to load the service index for source https://nuget.invalid/v3/index.json." -ExpectedSource $AdvisorySource).Problem
    Assert-SelfTestEqual 'a report naming no project is not checked' 'the report names no project' (Read-VulnerabilityReport -Json '{"sources":["https://api.nuget.org/v3/index.json"],"projects":[]}' -ExpectedSource $AdvisorySource).Problem
    $offline = '{"version":1,"sources":["C:/OutlookAI-Q5/nuget-offline"],"projects":[{"path":"C:/r/McpServer/A/A.csproj"}]}'
    Assert-SelfTestEqual 'silence from a feed that publishes no advisories is not checked' $true ([string](Read-VulnerabilityReport -Json $offline -ExpectedSource $AdvisorySource).Problem).Contains('proves nothing')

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
    # The shape of Microsoft's list on 2026-12-28, with releases made up after the real ones.
    $releases = @'
{"channel-version":"11.0","latest-release":"11.0.3","releases":[
 {"release-date":"2027-02-09","release-version":"11.0.3","security":true,"cve-list":[{"cve-id":"CVE-2027-0003"},{"cve-id":"CVE-2027-0004"}],"runtime":{"version":"11.0.3"}},
 {"release-date":"2027-01-12","release-version":"11.0.2","security":false,"cve-list":[],"runtime":{"version":"11.0.2"}},
 {"release-date":"2026-12-08","release-version":"11.0.1","security":true,"cve-list":[{"cve-id":"CVE-2026-0001"}],"runtime":{"version":"11.0.1"}},
 {"release-date":"2026-10-25","release-version":"11.0.0-rc.3","security":true,"cve-list":[],"runtime":{"version":"11.0.0-rc.3.26522.148"}}]}
'@
    $r = Read-RuntimeReleases -Json $releases -Pinned '11.0.1'
    Assert-SelfTestEqual 'a security release after the pinned one is a finding, a release that is none is not' @('.NET runtime 11.0.1 is pinned, and 11.0.3 (2027-02-09) is a security release after it: CVE-2027-0003, CVE-2027-0004') @($r.Newer)
    Assert-SelfTestEqual 'and the list is an answer' '' ([string]$r.Problem)
    $r = Read-RuntimeReleases -Json $releases -Pinned '11.0.3'
    Assert-SelfTestEqual 'the newest one pinned is clean' $true (@($r.Newer).Count -eq 0 -and $null -eq $r.Problem)
    Assert-SelfTestEqual 'a list without the pinned one is not checked' 'Microsoft''s release metadata does not name the pinned runtime 11.0.9' (Read-RuntimeReleases -Json $releases -Pinned '11.0.9').Problem
    foreach ($answer in @('', '<html>sign in</html>', '{"error":"no"}')) {
        Assert-SelfTestEqual "'$answer' is not checked" 'the answer is not Microsoft''s release metadata' (Read-RuntimeReleases -Json $answer -Pinned '11.0.1').Problem
    }
    Assert-SelfTestEqual 'the pin is where this script reads it' $true ((Get-PinnedRuntime ([System.IO.File]::ReadAllText((Join-Path $RepoRoot $RuntimePinFile)))) -match '^\d+\.\d+\.\d+$')

    Write-Host ''
    Write-Host '== the repository =='
    $projects = @(Get-ChildItem -LiteralPath (Join-Path $RepoRoot $ProjectRoot) -Filter '*.csproj' -Recurse -Depth 1 -File)
    Assert-SelfTestEqual "there are projects under $ProjectRoot to check" $true ($projects.Count -gt 0)

    Write-Host ''
    Write-Host 'NOT COVERED HERE: that nuget.org and Microsoft answer and the projects restore - only a run on the workstation settles that.'
    return (Complete-SelfTest)
}

# =============================================================================================
# MAIN
# =============================================================================================
if ($SelfTest) { exit (Invoke-SelfTest) }

$RepoRoot = [System.IO.Path]::GetFullPath($RepoRoot)
if (-not $OutDir) { $OutDir = New-DefaultOutDir -Root $RepoRoot -When (Get-Date) }
$OutDir = [System.IO.Path]::GetFullPath($OutDir)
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
    $report = Read-VulnerabilityReport -Json $text -ExpectedSource $AdvisorySource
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
$pinned = Get-PinnedRuntime ([System.IO.File]::ReadAllText((Join-Path $RepoRoot $RuntimePinFile)))
if (-not $pinned) { Say "REFUSED: $RuntimePinFile pins no .NET runtime this script can read."; exit 4 }
$runtimeAnswer = Join-Path $OutDir 'dotnet-releases.json'
$answer = ''
try {
    $ProgressPreference = 'SilentlyContinue'
    Invoke-WebRequest -Uri ($RuntimeReleases -f ($pinned -replace '\.\d+$', '')) -OutFile $runtimeAnswer -UseBasicParsing -TimeoutSec 100
    $answer = [System.IO.File]::ReadAllText($runtimeAnswer)
}
catch { Say "  $($_.Exception.Message)" }
$runtime = Read-RuntimeReleases -Json $answer -Pinned $pinned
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
