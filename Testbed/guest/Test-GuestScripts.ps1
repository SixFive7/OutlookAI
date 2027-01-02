# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    The self-test of the guest scripts that have none of their own, and of what holds for every script in this folder.

.DESCRIPTION
    Some guest scripts refuse every machine but a guest before they do anything, and the files that other scripts
    dot-source do nothing by themselves. So this script takes the functions it checks out of those files and calls them
    with made-up input. It needs no guest and no Outlook, and changes nothing.

    Testbed/host/Invoke-TestsOnBuildVm.ps1 runs it on the build VM with every other self-test.

.PARAMETER SelfTest
    Run the checks. Without it the script only says what it is for.

.EXAMPLE
    powershell.exe -NoProfile -File Testbed\guest\Test-GuestScripts.ps1 -SelfTest
#>
[CmdletBinding()]
param([switch] $SelfTest)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'ScriptHelpers.ps1')

# One function of a script in this folder, to dot-source.
function Get-FunctionOf([string] $Script, [string] $Name) {
    $ast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $PSScriptRoot $Script), [ref] $null, [ref] $null)
    $found = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $Name }, $true))
    if ($found.Count -ne 1) { throw "$Script defines $($found.Count) functions named $Name, not one" }
    return [scriptblock]::Create($found[0].Extent.Text)
}

# The lines of a script that time a wait by the clock: they make a later moment out of the present one, compare the present
# moment with another, or take an earlier one off it. Comments do not count.
function Get-ClockWait([string] $Text) {
    $tokens = $null
    [void][System.Management.Automation.Language.Parser]::ParseInput($Text, [ref] $tokens, [ref] $null)
    foreach ($comment in @($tokens | Where-Object { $_.Kind -eq 'Comment' } | Sort-Object { $_.Extent.StartOffset } -Descending)) {
        $Text = $Text.Remove($comment.Extent.StartOffset, $comment.Extent.EndOffset - $comment.Extent.StartOffset)
    }
    $now = '(\(Get-Date\)|\[DateTime\]::(Utc)?Now)'
    return @($Text -split "`r?`n" | Where-Object { $_ -match "(?i)$now(\.Add(Seconds|Minutes)\(|\s*-(lt|le|gt|ge)\b|\s*-\s*\`$\w+\))|-(lt|le|gt|ge)\s*$now" } | ForEach-Object { $_.Trim() })
}

function Invoke-SelfTest {
    Start-SelfTest

    # The clock of an offline Outlook guest can jump ahead in the middle of a run (Set-GuestClockHold.ps1 says why), and a
    # wait that goes by it is then over at once. The build VM's own script is left out: that machine has the real time.
    Write-Host '== no wait goes by the clock =='
    $byClock = @(
        '$until = (Get-Date).AddSeconds(30)'
        'while ((Get-Date) -lt $until) { Start-Sleep -Seconds 1 }'
        'if ($done -or [DateTime]::UtcNow -ge $until) { break }'
        '$spent = ((Get-Date) - $started).TotalSeconds'
        'while ($until -gt (Get-Date)) { }')
    Assert-SelfTestEqual 'each way to do it is seen' $byClock.Count @(Get-ClockWait ($byClock -join "`n")).Count
    $other = @(
        '$waited = [System.Diagnostics.Stopwatch]::StartNew(); while ($waited.Elapsed.TotalSeconds -lt 30) { }'
        '$stamp = (Get-Date).ToString("o")'
        '$age = ((Get-Date) - $process.StartTime).TotalSeconds'
        '# while ((Get-Date) -lt $until)')
    Assert-SelfTestEqual 'and a stopwatch, a time stamp, the age of a process and a comment are none' 0 @(Get-ClockWait ($other -join "`n")).Count
    foreach ($file in @(Get-ChildItem -LiteralPath $PSScriptRoot -Filter '*.ps1' | Where-Object { @('Invoke-BuildVmRun.ps1', 'Test-GuestScripts.ps1') -notcontains $_.Name })) {
        $found = @(Get-ClockWait ([System.IO.File]::ReadAllText($file.FullName)))
        Assert-SelfTestEqual "$($file.Name) times no wait by the clock" '' ($found -join ' | ')
    }

    return (Complete-SelfTest)
}

if ($SelfTest) { exit (Invoke-SelfTest) }
Write-Host 'Checks the guest scripts that have no self-test of their own. Give -SelfTest.'
exit 1
