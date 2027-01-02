# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    The self-test of ScriptHelpers.ps1: that the assertions every self-test makes are strict, through the parts of them
    that decide and count nothing.

.DESCRIPTION
    Run it as Testbed/guest/ScriptHelpers.SelfTest.ps1 -SelfTest. The helpers have no such switch, because they take no
    parameters. What else they hold is tested by the scripts that use it.

.PARAMETER SelfTest
    The one thing this file does.
#>
[CmdletBinding()]
param([switch] $SelfTest)

$ErrorActionPreference = 'Stop'

. (Join-Path $PSScriptRoot 'ScriptHelpers.ps1')

if (-not $SelfTest) { Write-Host 'This is the self-test of ScriptHelpers.ps1. Run it with -SelfTest.'; exit 1 }

Start-SelfTest
$list = New-Object 'System.Collections.Generic.List[string]'
$list.Add('a')
Assert-SelfTestTrue '$null and an empty string differ' ($null -ne (Get-SelfTestMismatch $null ''))
Assert-SelfTestTrue 'an empty string and an empty array differ' ($null -ne (Get-SelfTestMismatch '' @()))
Assert-SelfTestTrue '$null and an empty array differ' ($null -ne (Get-SelfTestMismatch $null @()))
Assert-SelfTestTrue 'a one-item array is not its item' ($null -ne (Get-SelfTestMismatch @('x') 'x'))
Assert-SelfTestTrue 'the string [x] is not the array x, though both are written [x]' ($null -ne (Get-SelfTestMismatch '[x]' @('x')))
Assert-SelfTestTrue 'the string <null> is not $null' ($null -ne (Get-SelfTestMismatch '<null>' $null))
Assert-SelfTestTrue 'an item with a comma in it is not two items' ($null -ne (Get-SelfTestMismatch @('a, b') @('a', 'b')))
Assert-SelfTestTrue 'arrays agree item by item, nested ones too' ($null -eq (Get-SelfTestMismatch @(1, @(2, 3)) @(1, @(2, 3))))
Assert-SelfTestTrue 'case counts' ($null -ne (Get-SelfTestMismatch 'A' 'a'))
Assert-SelfTestTrue 'a soft hyphen counts, which -ceq ignores' ($null -ne (Get-SelfTestMismatch 'ab' "a$([char]0x00AD)b"))
Assert-SelfTestTrue 'a zero-width space counts, which -ceq ignores under PowerShell 7' ($null -ne (Get-SelfTestMismatch 'ab' "a$([char]0x200B)b"))
Assert-SelfTestTrue 'a scalar is compared by its text: 3 and ''3'' agree' ($null -eq (Get-SelfTestMismatch 3 '3'))
Assert-SelfTestTrue 'two hashtables are not compared at all' ([string](Get-SelfTestMismatch @{ a = 1 } @{ a = 1 })).Contains('System.Collections.Hashtable')
Assert-SelfTestTrue 'nor a list inside an array' ([string](Get-SelfTestMismatch (, $list) 'a')).Contains('System.Collections.Generic.List')
Assert-SelfTestTrue 'a condition that is $true holds' ($null -eq (Get-SelfTestConditionMismatch $true))
Assert-SelfTestEqual 'a condition that is $false fails' 'expected True, got False' (Get-SelfTestConditionMismatch $false)
Assert-SelfTestTrue 'a string is no condition' ([string](Get-SelfTestConditionMismatch 'yes')).Contains('System.String, which is no bool')
Assert-SelfTestTrue 'nor a number' ([string](Get-SelfTestConditionMismatch 1)).Contains('System.Int32, which is no bool')
Assert-SelfTestTrue 'nor an array holding $true' ([string](Get-SelfTestConditionMismatch @($true))).Contains('System.Object[], which is no bool')
Assert-SelfTestTrue 'nor $null' ([string](Get-SelfTestConditionMismatch $null)).Contains('got nothing, which is no bool')
Assert-SelfTestTrue 'a block that refuses with the words asked for holds' ($null -eq (Get-SelfTestRefusalMismatch { throw 'REFUSED: no AppId' } 'AppId'))
Assert-SelfTestEqual 'one that refuses with other words fails, and says what it said' 'expected a refusal containing [AppId], got [REFUSED: other]' (Get-SelfTestRefusalMismatch { throw 'REFUSED: other' } 'AppId')
Assert-SelfTestEqual 'one that does not refuse fails' 'expected a refusal containing [AppId], got none' (Get-SelfTestRefusalMismatch { 'fine' } 'AppId')
Assert-SelfTestTrue 'with no words asked for, any refusal holds' ($null -eq (Get-SelfTestRefusalMismatch { throw 'anything' } ''))
$checks = $script:SelfTestChecks
$failures = $script:SelfTestFailures
Write-Host '  (three sample tallies follow, none of them this self-test''s)'
$script:SelfTestChecks = 2
$script:SelfTestFailures = @('a sample failure')
$failing = @(Complete-SelfTest -Note 'a sample tally with one failure')
$script:SelfTestChecks = 2
$script:SelfTestFailures = @()
$passing = @(Complete-SelfTest -Note 'a sample tally with none')
$script:SelfTestChecks = 0
$empty = @(Complete-SelfTest -Note 'a sample tally with no assertion')
$script:SelfTestChecks = $checks
$script:SelfTestFailures = $failures
Assert-SelfTestTrue 'Complete-SelfTest returns one [int], 1, for a tally with a failure' ($failing.Count -eq 1 -and $failing[0] -is [int] -and $failing[0] -eq 1)
Assert-SelfTestTrue 'and 0 for one without' ($passing.Count -eq 1 -and $passing[0] -is [int] -and $passing[0] -eq 0)
Assert-SelfTestTrue 'and 1 for one that asserted nothing' ($empty.Count -eq 1 -and $empty[0] -is [int] -and $empty[0] -eq 1)

Assert-SelfTestEqual 'the SHA-256 of a text is that of its UTF-8 bytes, in lower case' 'd1d7ea2038ab65efc0590ac573edd92a992f7d7b006671d70820b9472d38e837' (Get-TextSha256 "$([char]0x00E9)A")

exit (Complete-SelfTest)
