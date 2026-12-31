# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1
<#
.SYNOPSIS
    Fails when a WMI query that lists every process, or reads every property of the operating system,
    reaches OutlookAI's code or scripts beyond the few its baseline allows (238 (a), decided 2026-11-30).

.DESCRIPTION
    WHY. On the maintainer's PC, with about 19,000 threads running, one Win32_Process query to Windows'
    management service costs 0.6 to 0.8 s of processor in the WMI service whatever it asks for - a filter
    on one process id included - and a Win32_OperatingSystem query asking for every property costs about
    as much; the load investigation of 2026-11-20 measured both (runbook section 4.13). The testbed's
    runners stopped polling with them on 2026-11-18, and this guard keeps them from creeping back.

    TWO RULES, per line of code, comments and help text left out:
      process  Win32_Process named in a query - Get-CimInstance, Get-WmiObject, a WQL text or a C#
               searcher. Win32_Process.Create, which starts a process and lists none, and the class
               Win32_ProcessStartup are no query.
      osAll    Win32_OperatingSystem read with every property: Get-CimInstance or Get-WmiObject without
               -Property, or SELECT * FROM it. Naming the properties - -Property FreePhysicalMemory, or
               SELECT LastBootUpTime FROM - keeps it narrow, and passes.

    THE BASELINE, Tools/Checks/wmi-queries.json: per file and rule, the findings the tree may still hold,
    and not one more - each with why it was let stand. A finding beyond it fails; a file below it passes
    and says the baseline can drop.

      -SelfTest  Pins both rules on sample lines, and that the baseline reads. No repository scan.

.PARAMETER RepoRoot
    Repository root. Defaults to two levels above this script.

.EXAMPLE
    pwsh -File Tools/Checks/check-wmi-queries.ps1
#>
[CmdletBinding()]
param(
    [string] $RepoRoot,
    [switch] $SelfTest
)
# Defaults that need $PSScriptRoot are set HERE, not in param(): Windows PowerShell 5.1 leaves
# $PSScriptRoot empty while param() defaults are evaluated under -File (check-measurement-privacy.ps1).
if (-not $PSBoundParameters.ContainsKey('RepoRoot')) { $RepoRoot = (Split-Path -Parent (Split-Path -Parent $PSScriptRoot)) }

$ErrorActionPreference = 'Stop'
if (Test-Path Variable:\PSNativeCommandUseErrorActionPreference) {
    $PSNativeCommandUseErrorActionPreference = $false
}

# The files scanned: code and scripts. Markdown and the like describe these queries, and may.
$CodeExtensions = @('.ps1', '.psm1', '.psd1', '.cs', '.iss', '.vbs', '.cmd', '.bat', '.js', '.ts', '.py')
$BaselineFile = 'Tools/Checks/wmi-queries.json'

# =============================================================================================
# PURE. -SelfTest pins every one.
# =============================================================================================

# The rules one line of code breaks: 'process', 'osAll', both or none.
function Get-WmiQueryFindings {
    param([string] $Line)
    $found = @()
    if ($Line -match '(?i)\bWin32_Process\b(?!Startup)' -and $Line -notmatch '(?i)-MethodName\s+[''"]?Create\b' -and $Line -notmatch '(?i)\bWin32_Process\b[''"]?\s*\)?\s*\.\s*Create\b') {
        $found += 'process'
    }
    if ($Line -match '(?i)\bWin32_OperatingSystem\b') {
        $cmdlet = ($Line -match '(?i)(\bGet-CimInstance\b|\bGet-WmiObject\b|\bgcim\b|\bgwmi\b)') -and ($Line -notmatch '(?i)\s-Property\b') -and ($Line -notmatch '(?i)\bSELECT\b')
        $star = $Line -match '(?i)\bSELECT\s+\*\s+FROM\s+Win32_OperatingSystem\b'
        if ($cmdlet -or $star) { $found += 'osAll' }
    }
    return $found
}

# Whether a line is a comment, by the file's kind - help text inside a PowerShell <# #> block is
# judged by the caller, which follows the block.
function Test-CommentLine {
    param([string] $Line, [string] $Extension)
    $t = $Line.TrimStart()
    switch ($Extension) {
        { @('.ps1', '.psm1', '.psd1', '.py') -contains $_ } { return $t.StartsWith('#') }
        { @('.cs', '.js', '.ts') -contains $_ } { return ($t.StartsWith('//') -or $t.StartsWith('*') -or $t.StartsWith('/*')) }
        '.iss' { return ($t.StartsWith(';') -or $t.StartsWith('//')) }
        '.vbs' { return ($t.StartsWith("'") -or $t -match '^(?i)rem\b') }
        { @('.cmd', '.bat') -contains $_ } { return ($t -match '^(?i)(rem\b|::)') }
    }
    return $false
}

# Every finding in one file's text: Line (1-based), Rule and the line itself.
function Get-FileFindings {
    param([string] $Text, [string] $Extension)
    $findings = @()
    # Both rules are about a class whose name begins with Win32_, so a file without that, and below a line without it,
    # is passed over. Judging every line of 771 files took 69 s under Windows PowerShell, and this takes 2 (2026-12-28).
    if (([string]$Text).IndexOf('Win32_', [System.StringComparison]::OrdinalIgnoreCase) -lt 0) { return $findings }
    $inHelp = $false
    $n = 0
    foreach ($line in ([string]$Text -split "`r?`n")) {
        $n++
        if (@('.ps1', '.psm1', '.psd1') -contains $Extension) {
            if ($inHelp) {
                if ($line.Contains('#>')) { $inHelp = $false }
                continue
            }
            if ($line.TrimStart().StartsWith('<#')) {
                if (-not $line.Contains('#>')) { $inHelp = $true }
                continue
            }
        }
        if ($line.IndexOf('Win32_', [System.StringComparison]::OrdinalIgnoreCase) -lt 0) { continue }
        if (Test-CommentLine -Line $line -Extension $Extension) { continue }
        foreach ($rule in @(Get-WmiQueryFindings -Line $line)) {
            $findings += [pscustomobject]@{ Line = $n; Rule = $rule; Text = $line.Trim() }
        }
    }
    return $findings
}

# The baseline's verdict on the findings, per file and rule: Over - each beyond what the baseline lets
# stand - and Under - each file and rule below it, whose baseline can drop.
function Compare-WmiBaseline {
    param([hashtable] $Counts, [object] $Baseline)
    $over = @()
    $under = @()
    $allowed = @{}
    if ($null -ne $Baseline -and $null -ne $Baseline.allowed) {
        foreach ($p in $Baseline.allowed.PSObject.Properties) { $allowed[$p.Name] = $p.Value }
    }
    foreach ($key in @($Counts.Keys | Sort-Object)) {
        $file, $rule = $key -split '\|', 2
        $may = 0
        if ($allowed.ContainsKey($file) -and $null -ne $allowed[$file].$rule) { $may = [int]$allowed[$file].$rule }
        if ($Counts[$key] -gt $may) { $over += "$file - $rule $($Counts[$key]), the baseline lets $may stand" }
    }
    foreach ($file in @($allowed.Keys | Sort-Object)) {
        foreach ($rule in @('process', 'osAll')) {
            if ($null -eq $allowed[$file].$rule) { continue }
            $may = [int]$allowed[$file].$rule
            $has = 0
            if ($Counts.ContainsKey("$file|$rule")) { $has = [int]$Counts["$file|$rule"] }
            if ($has -lt $may) { $under += "$file - $rule $has, under the baseline's ${may}: lower it" }
        }
    }
    return [pscustomobject]@{ Over = $over; Under = $under }
}

# Every program call goes through Invoke-NativeCommand, so that Windows PowerShell 5.1 cannot end the
# script on a program's first stderr line (Q78), and the self-test asserts through the shared assertions
# (Q232 (1)) - both Testbed/guest/ScriptHelpers.ps1's.
. (Join-Path $PSScriptRoot '..\..\Testbed\guest\ScriptHelpers.ps1')

function Invoke-SelfTest {
    Start-SelfTest
    Write-Host "check-wmi-queries.ps1 -SelfTest under PowerShell $($PSVersionTable.PSVersion). The rules on sample lines; no repository scan."

    Assert-SelfTestEqual 'Get-CimInstance on Win32_Process, filtered or not, is a process query' @('process', 'process') @((Get-WmiQueryFindings '$p = Get-CimInstance -ClassName Win32_Process -Filter "ProcessId = 4"'), (Get-WmiQueryFindings 'gcim Win32_Process'))
    Assert-SelfTestEqual 'and so is Get-WmiObject, and a WQL text' @('process', 'process') @((Get-WmiQueryFindings 'Get-WmiObject Win32_Process'), (Get-WmiQueryFindings '$q = "SELECT Name FROM Win32_Process WHERE ParentProcessId = 1"'))
    Assert-SelfTestEqual 'and a C# searcher' 'process' (Get-WmiQueryFindings 'using (var s = new ManagementObjectSearcher("SELECT CommandLine FROM Win32_Process"))')
    Assert-SelfTestEqual 'starting a process through Win32_Process.Create lists none' $null (Get-WmiQueryFindings '$created = Invoke-CimMethod -ClassName Win32_Process -MethodName Create -Arguments @{ CommandLine = $c }')
    Assert-SelfTestEqual 'nor does ([wmiclass]''Win32_Process'').Create, nor a message that names the method' @($null, $null) @((Get-WmiQueryFindings '([wmiclass]''Win32_Process'').Create($c)'), (Get-WmiQueryFindings 'Say "janitor: Win32_Process.Create returned 8"'))
    Assert-SelfTestEqual 'and Win32_ProcessStartup is another class' $null (Get-WmiQueryFindings '$hidden = New-CimInstance -CimClass (Get-CimClass -ClassName Win32_ProcessStartup) -ClientOnly')
    Assert-SelfTestEqual 'Win32_OperatingSystem with every property is refused' @('osAll', 'osAll', 'osAll') @((Get-WmiQueryFindings '$os = Get-CimInstance Win32_OperatingSystem'), (Get-WmiQueryFindings '(Get-WmiObject -Class Win32_OperatingSystem).LastBootUpTime'), (Get-WmiQueryFindings 'Get-CimInstance -Query "SELECT * FROM Win32_OperatingSystem"'))
    Assert-SelfTestEqual 'named properties keep it narrow' @($null, $null, $null) @((Get-WmiQueryFindings '$os = Get-CimInstance -ClassName Win32_OperatingSystem -Property FreePhysicalMemory, TotalVisibleMemorySize'), (Get-WmiQueryFindings 'Get-CimInstance -Query "SELECT LastBootUpTime FROM Win32_OperatingSystem"'), (Get-WmiQueryFindings '$x = "the Win32_OperatingSystem class"'))
    Assert-SelfTestEqual 'a comment or help text is no code' @(0, 0, 0, 1) @(@(Get-FileFindings -Text "# Get-CimInstance Win32_Process`r`n" -Extension '.ps1').Count, @(Get-FileFindings -Text "<#`r`n  gcim Win32_Process`r`n#>`r`n" -Extension '.ps1').Count, @(Get-FileFindings -Text "// new ManagementObjectSearcher(""SELECT * FROM Win32_Process"")`n" -Extension '.cs').Count, @(Get-FileFindings -Text "<#`r`nhelp`r`n#>`r`ngcim Win32_Process`r`n" -Extension '.ps1').Count)
    Assert-SelfTestEqual 'a finding names its line' '3|process' ('{0}|{1}' -f @(Get-FileFindings -Text "a`r`nb`r`n`$p = gwmi Win32_Process`r`n" -Extension '.ps1')[0].Line, @(Get-FileFindings -Text "a`r`nb`r`n`$p = gwmi Win32_Process`r`n" -Extension '.ps1')[0].Rule)
    Assert-SelfTestEqual 'and is found in any case, among lines that name no such class' '3|process' ((Get-FileFindings -Text "a`nb`n`$p = gwmi win32_process`nc" -Extension '.ps1' | ForEach-Object { '{0}|{1}' -f $_.Line, $_.Rule }) -join ';')
    $base = [pscustomobject]@{ allowed = [pscustomobject]@{ 'a.ps1' = [pscustomobject]@{ process = 1; why = 'x' } } }
    $cmp = Compare-WmiBaseline -Counts @{ 'a.ps1|process' = 2; 'b.ps1|osAll' = 1 } -Baseline $base
    Assert-SelfTestEqual 'one beyond the baseline fails, and one the baseline never allowed' 'a.ps1 - process 2, the baseline lets 1 stand|b.ps1 - osAll 1, the baseline lets 0 stand' ($cmp.Over -join '|')
    Assert-SelfTestEqual 'one under it passes, and says the baseline can drop' 'a.ps1 - process 0, under the baseline''s 1: lower it' ((Compare-WmiBaseline -Counts @{} -Baseline $base).Under -join '|')
    $baseline = $null
    try { $baseline = [System.IO.File]::ReadAllText((Join-Path $RepoRoot $BaselineFile)) | ConvertFrom-Json } catch { }
    Assert-SelfTestEqual 'the baseline reads, and every entry says why it stands' @($true, $true) @(($null -ne $baseline -and $null -ne $baseline.allowed), (@($baseline.allowed.PSObject.Properties | Where-Object { -not [string]$_.Value.why }).Count -eq 0))

    return (Complete-SelfTest)
}

if ($SelfTest) { exit (Invoke-SelfTest) }

# =============================================================================================
# THE TREE.
# =============================================================================================

Write-Host "Checking that no expensive WMI query has reached $RepoRoot"
Write-Host ''
$files = @()
try {
    Push-Location $RepoRoot
    $files = @(Invoke-NativeCommand { & git ls-files 2>$null })
    if ($LASTEXITCODE -ne 0) { $files = @() }
} finally {
    Pop-Location
}
if ($files.Count -eq 0) {
    Write-Host "::error::WMI QUERIES - git ls-files returned nothing under $RepoRoot; a clean result from an empty list would prove nothing."
    exit 1
}

$counts = @{}
$where = @()
$scanned = 0
foreach ($file in $files) {
    $ext = [System.IO.Path]::GetExtension($file).ToLowerInvariant()
    if ($CodeExtensions -notcontains $ext) { continue }
    if ($file -ceq $BaselineFile -or $file -ceq 'Tools/Checks/check-wmi-queries.ps1') { continue }
    $full = Join-Path $RepoRoot $file
    if (-not (Test-Path -LiteralPath $full -PathType Leaf)) { continue }
    $scanned++
    $text = [System.IO.File]::ReadAllText($full)
    foreach ($f in @(Get-FileFindings -Text $text -Extension $ext)) {
        $key = "$file|$($f.Rule)"
        if (-not $counts.ContainsKey($key)) { $counts[$key] = 0 }
        $counts[$key]++
        $where += "$($file):$($f.Line) $($f.Rule) - $($f.Text)"
    }
}

$baseline = $null
try { $baseline = [System.IO.File]::ReadAllText((Join-Path $RepoRoot $BaselineFile)) | ConvertFrom-Json }
catch { Write-Host "::error::WMI QUERIES - $BaselineFile cannot be read: $($_.Exception.Message)"; exit 1 }
$cmp = Compare-WmiBaseline -Counts $counts -Baseline $baseline

foreach ($u in $cmp.Under) { Write-Host "  NOTE $u" }
if ($cmp.Over.Count -gt 0) {
    Write-Host "::error::WMI QUERIES - beyond the baseline ($BaselineFile):"
    foreach ($o in $cmp.Over) { Write-Host "    $o" }
    Write-Host '    every finding:'
    foreach ($w in $where) { Write-Host "      $w" }
    Write-Host '    Ask for what is needed instead: Get-Process for processes, -Property for the operating system''s values (runbook section 4.13).'
    exit 1
}
$held = 0
foreach ($v in $counts.Values) { $held += [int]$v }
Write-Host "No expensive WMI query beyond the baseline in $scanned code files ($held the baseline lets stand)."
exit 0
