# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1
<#
.SYNOPSIS
    On a test guest, for one run: lets a program ask for administrator rights without a prompt, and makes two small
    services that depend on Windows Search - so that a live test can watch OutlookAI restart it.

.DESCRIPTION
    For T2/LiveSearchRepairTests (question 260, 2026-12-28). The repair restart_windows_search starts Windows' own net.exe
    with administrator rights, and Windows asks the person at the PC for them. Nobody sits at a guest. The live runner runs
    this once before the suite when it is given -SearchRepairs (Testbed/host/Invoke-LiveTierOnGuest.ps1); the checkpoint
    restored at the end of the run takes all of it away again, so there is no undo here.

    WHAT IT WRITES, elevated:
      HKLM\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\System, ConsentPromptBehaviorAdmin = 0: "elevate without
        prompting". The program still asks for the rights as it does on any PC, and Windows gives them without a question
        (measured on OutlookAI-Unindexed 2026-10-03, Docs/live-tier-on-the-vm.md, the proof of Q128, row 10). The one test that
        watches Windows ask has the question back for as long as it takes (Serve-SearchServiceRequests.ps1, ask-for-rights).
      <Folder>\OutlookAITestService.exe, compiled here with the .NET Framework's own compiler: a service that does nothing. Told to,
        by the file refuse-to-start.txt beside it, it does not start.
      Two services of it that depend on WSearch: OutlookAITestFollows, which starts whenever it is asked, and
        OutlookAITestRefuses, which looks at that file. A user who is logged on may start both, because the suite, which runs NOT
        elevated, has to.
      <Folder>\prepared.txt, last: a test looks for it, and says when it is not there.

    It says PREPARED and ends with 0, or it throws.

    WINDOWS POWERSHELL 5.1. Never on the maintainer's workstation: it refuses a computer whose name is not a test guest's.
#>
[CmdletBinding()]
param([string] $Folder = 'C:\OutlookAI-Q5\search-repairs')

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'ScriptHelpers.ps1')
$ExpectedUser = @('vmadmin')
$ExpectedComputerNamePrefix = 'OAI-'
Assert-TestbedGuestIdentity -Why 'This script lets every program on the machine take administrator rights without a question, and makes two services.'
if ($env:COMPUTERNAME -notin @('OAI-INDEXED', 'OAI-UNINDEXED')) {
    throw "REFUSING TO RUN: '$env:COMPUTERNAME' is not an Outlook test guest."
}

New-Item -ItemType Directory -Force -Path $Folder | Out-Null
$program = Join-Path $Folder 'OutlookAITestService.exe'
Add-Type -ReferencedAssemblies 'System.ServiceProcess' -OutputType ConsoleApplication -OutputAssembly $program -TypeDefinition @'
using System;
using System.IO;
using System.ServiceProcess;

/// <summary>A service that does nothing. Its one argument is its name; the one called Refuses does not start while the file says so.</summary>
public sealed class OutlookAITestService : ServiceBase
{
    private OutlookAITestService(string name) { ServiceName = name; }

    protected override void OnStart(string[] args)
    {
        if (ServiceName.EndsWith("Refuses", StringComparison.Ordinal) && File.Exists(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "refuse-to-start.txt")))
        {
            throw new InvalidOperationException("Told not to start by refuse-to-start.txt.");
        }
    }

    public static void Main(string[] args) { Run(new OutlookAITestService(args[0])); }
}
'@

foreach ($name in @('OutlookAITestFollows', 'OutlookAITestRefuses')) {
    New-Service -Name $name -BinaryPathName "`"$program`" $name" -DependsOn 'WSearch' -StartupType Manual | Out-Null

    # Windows' own rights for a new service, and RP (start) for whoever is logged on.
    $said = Invoke-NativeCommand { & sc.exe sdset $name 'D:(A;;CCLCSWRPWPDTLOCRRC;;;SY)(A;;CCDCLCSWRPWPDTLOCRSDRCWDWO;;;BA)(A;;CCLCSWRPLOCRRC;;;AU)' 2>&1 } | Out-String
    if ($LASTEXITCODE -ne 0) { throw "sc.exe sdset $name answered ${LASTEXITCODE}: $($said.Trim())" }
    Start-Service $name
}

Set-ItemProperty -LiteralPath 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\System' -Name 'ConsentPromptBehaviorAdmin' -Value 0 -Type DWord
$behavior = (Get-ItemProperty -LiteralPath 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\System').ConsentPromptBehaviorAdmin
[System.IO.File]::WriteAllText((Join-Path $Folder 'prepared.txt'), "ConsentPromptBehaviorAdmin $behavior")
"PREPARED ConsentPromptBehaviorAdmin $behavior; services $((Get-Service OutlookAITest*, WSearch | ForEach-Object { "$($_.Name) $($_.Status)" }) -join ', ')"
exit 0
