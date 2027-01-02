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

    Write-Host ''
    Write-Host '== ScriptHelpers.ps1: the guest guard looks at the user and at the computer =='
    $user = $env:USERNAME; $computer = $env:COMPUTERNAME
    $script:ExpectedUser = @('vmadmin')
    try {
        $env:USERNAME = 'vmadmin'; $env:COMPUTERNAME = 'OAI-INDEXED'
        Assert-SelfTestEqual 'a test guest passes, in a script that names no computer too' '' ([string](Assert-TestbedGuestIdentity))
        $env:COMPUTERNAME = 'DEV-PC'
        Assert-SelfTestThrows 'the guests'' user on another computer is refused' { Assert-TestbedGuestIdentity } 'DEV-PC'
        $env:USERNAME = 'somebody'; $env:COMPUTERNAME = 'OAI-INDEXED'
        Assert-SelfTestThrows 'and so is another user on a guest' { Assert-TestbedGuestIdentity } 'somebody'
    }
    finally { $env:USERNAME = $user; $env:COMPUTERNAME = $computer }

    Write-Host ''
    Write-Host '== Connect-ExchangeAccount.ps1: what it writes of the windows it sees =='
    # ps51-native-stderr-ok: dot-sources functions of a script, no program
    foreach ($name in @('Short', 'Format-TopWindow', 'Test-SaysSignedOut')) { . (Get-ScriptFunction (Join-Path $PSScriptRoot 'Connect-ExchangeAccount.ps1') $name) }
    $window = [pscustomobject]@{ Name = 'A subject - Message (HTML)'; Class = 'rctrl_renwnd32'; Process = 'OUTLOOK'; Handle = 7; Offscreen = $false; MailWindow = $true }
    Assert-SelfTestEqual 'the title of a mail window stays out of the record' 'TOP "(a mail window)" class=rctrl_renwnd32 process=OUTLOOK handle=7 offscreen=False (Outlook window - not walked)' (Format-TopWindow $window)
    $window.Name = 'Email Account Setup'; $window.Class = 'NUIDialog'; $window.MailWindow = $false
    Assert-SelfTestEqual 'and that of any other window is in it' 'TOP "Email Account Setup" class=NUIDialog process=OUTLOOK handle=7 offscreen=False' (Format-TopWindow $window)
    Assert-SelfTestTrue 'a page that says the session is signed out is known' ((Test-SaysSignedOut @('Sign out', 'You signed out of your account')) -and (Test-SaysSignedOut @("It's a good idea to close all browser windows.")))
    Assert-SelfTestTrue 'and one that still loads, or asks which account, is not it' (-not (Test-SaysSignedOut @('Sign out', 'Pick an account', 'Which account do you want to sign out of?', '')))

    Write-Host ''
    Write-Host '== Register-InteractiveTask.ps1: no second piece of work beside one that still runs =='
    # ps51-native-stderr-ok: dot-sources one function of a script, no program
    . (Get-ScriptFunction (Join-Path $PSScriptRoot 'Register-InteractiveTask.ps1') 'Wait-TaskEnd')
    Assert-SelfTestEqual 'a task that runs on is waited for, and then not taken over' $false (Wait-TaskEnd { 'Running' } 1)
    $states = New-Object System.Collections.Generic.Queue[string] (, [string[]]@('Running', 'Running', 'Ready'))
    Assert-SelfTestEqual 'one that ends meanwhile is' $true (Wait-TaskEnd { $states.Dequeue() } 30)
    Assert-SelfTestEqual 'and so is one that is gone' $true (Wait-TaskEnd { $null } 30)

    Write-Host ''
    Write-Host '== Set-AccountSignature.ps1: a second run is no change the server refuses =='
    # ps51-native-stderr-ok: dot-sources one function of a script, no program
    . (Get-ScriptFunction (Join-Path $PSScriptRoot 'Set-AccountSignature.ps1') 'Get-SignatureCall')
    $default = @{ account = 'identity@vm.invalid' }
    $call = Get-SignatureCall $false 'Identity' 'a text' '' '' $default
    Assert-SelfTestEqual 'a new signature is made from its text' 'create a text' "$($call['action']) $($call['body_text'])"
    $call = Get-SignatureCall $true 'Identity' 'a text' '' '' $default
    Assert-SelfTestEqual 'one that is there is only made the default' 'action=set_default default_for name=Identity' (@($call.Keys | Sort-Object | ForEach-Object { if ($_ -eq 'default_for') { $_ } else { "$_=$($call[$_])" } }) -join ' ')
    $call = Get-SignatureCall $true 'Identity' 'a text' '<p>a text</p>' '{\rtf1 a text}' $default
    Assert-SelfTestEqual 'and with every form given it is changed' 'update a text <p>a text</p> {\rtf1 a text}' "$($call['action']) $($call['body_text']) $($call['body_html']) $($call['body_rtf'])"

    Write-Host ''
    Write-Host '== Complete-FirstLogon.ps1: the number of a language, and the keyboard under it =='
    # ps51-native-stderr-ok: dot-sources functions of a script, no program
    foreach ($name in @('Get-LanguageNumber', 'Get-InputMethodProblem')) { . (Get-ScriptFunction (Join-Path $PSScriptRoot 'Complete-FirstLogon.ps1') $name) }
    Assert-SelfTestEqual 'a language with a number of its own has that one' '0413' (Get-LanguageNumber 'nl-NL' $null)
    Assert-SelfTestEqual 'one that Windows gave a number has the number Windows keeps for it' '2400' (Get-LanguageNumber 'en-NL' 0x2400)
    Assert-SelfTestEqual 'and one that Windows gave none has none' '' (Get-LanguageNumber 'en-DE' $null)
    Assert-SelfTestEqual 'the keyboard under the language''s own number is right' '' (Get-InputMethodProblem -Tag 'en-NL' -Tips @('2400:00020409') -Number '2400' -Keyboard '00020409')
    Assert-SelfTestTrue 'under another language''s number it is not' ((Get-InputMethodProblem -Tag 'en-NL' -Tips @('2000:00020409') -Number '2400' -Keyboard '00020409').Contains('its own number is 2400'))
    Assert-SelfTestTrue 'nor is another keyboard, nor no input method at all' ((Get-InputMethodProblem -Tag 'nl-NL' -Tips @('0413:00000409') -Number '0413' -Keyboard '00020409') -and (Get-InputMethodProblem -Tag 'nl-NL' -Tips @() -Number '0413' -Keyboard '00020409'))

    Write-Host ''
    Write-Host '== Serve-SearchServiceRequests.ps1: an earlier start does not answer for this one =='
    $serve = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $PSScriptRoot 'Serve-SearchServiceRequests.ps1'), [ref] $null, [ref] $null)
    $commands = @($serve.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true))
    $steps = @($commands | Where-Object { $_.GetCommandName() -eq 'Start-ScheduledTask' -or ($_.GetCommandName() -eq 'Remove-Item' -and $_.Extent.Text.Contains("'serving'")) } | Sort-Object { $_.Extent.StartOffset } | ForEach-Object { $_.GetCommandName() })
    Assert-SelfTestEqual 'the mark that says SERVING goes before the task that makes it starts' 'Remove-Item, Start-ScheduledTask' ($steps -join ', ')
    Add-Type -TypeDefinition (@($serve.FindAll({ param($n) $n -is [System.Management.Automation.Language.StringConstantExpressionAst] -and $n.Value.Contains('class Freezer') }, $true))[0].Value)
    Assert-SelfTestEqual 'what freezes and ends processes compiles, and has done nothing yet' 'nothing was frozen or ended' ([OutlookAI.Testbed.Freezer]::Stop())

    Write-Host ''
    Write-Host '== OutlookDialogUia.ps1: a dialog is closed when its window is gone =='
    . (Join-Path $PSScriptRoot 'OutlookDialogUia.ps1')
    Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes
    Add-Type -Namespace OaiSelfTest -Name Desktop -MemberDefinition '[DllImport("user32.dll")] public static extern IntPtr GetDesktopWindow();'
    # A dialog with a Cancel button, whose press does nothing here. The desktop stands for a window that stays.
    function Find-Named { return 'the Cancel button' }
    function Invoke-Button { }
    $ReportLines = New-Object System.Collections.Generic.List[string]
    Assert-SelfTestEqual 'one that stays after its Cancel was pressed is not closed' $false (Close-WithCancel ([pscustomobject]@{ Current = [pscustomobject]@{ NativeWindowHandle = [OaiSelfTest.Desktop]::GetDesktopWindow() } }) 'a dialog')
    Assert-SelfTestEqual 'and one that is gone is' $true (Close-WithCancel ([pscustomobject]@{ Current = [pscustomobject]@{ NativeWindowHandle = [IntPtr]1 } }) 'a dialog')
    Remove-Item -LiteralPath 'function:Find-Named', 'function:Invoke-Button'

    return (Complete-SelfTest)
}

if ($SelfTest) { exit (Invoke-SelfTest) }
Write-Host 'Checks the guest scripts that have no self-test of their own. Give -SelfTest.'
exit 1
