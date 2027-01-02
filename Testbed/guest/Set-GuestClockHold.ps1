# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    Keeps the clock of an offline Outlook test guest at the time of its checkpoint for a whole run, by turning off Windows'
    own hourly check against the hardware clock.

.DESCRIPTION
    The offline Outlook guests get no time from the host, and every run restores a checkpoint whose clock stands just after
    the test data was made. When no time service is in control, Windows compares its clock with the hardware clock once an
    hour, from an hour after the boot, and corrects a difference of more than a minute. A virtual machine's hardware clock
    follows the host's real time. So without this the clock would jump to today's date in the middle of a longer run, and the
    test data would be old.

    SetSystemTimeAdjustment(increment, FALSE) turns that check off and leaves the clock's pace as it is. It lives in memory
    only, so a restore undoes it: Testbed/host/Invoke-LiveTierOnGuest.ps1 runs this after every restore of such a guest, and
    runs no test when it did not take.

    Windows PowerShell 5.1 or PowerShell 7.

.PARAMETER Execute
    Turn the check off and read it back. Prints CLOCK-HOLD adjustment=<n> increment=<n> disabled=False and exits 0; exits 1
    in any other state, or after CLOCK-HOLD-FAILED <why>. Needs an elevated session, which session 0 over PowerShell Direct
    is.

.PARAMETER Verify
    Only read: the same line, and exit 0 when the check is off, 1 when it is on.

.PARAMETER SelfTest
    Check that the calls compile, the line this prints and how a state is judged. Reads the state once and changes nothing.

.PARAMETER ExpectedUser
    The users a test guest may be logged on as. Anybody else is refused.

.PARAMETER ExpectedComputerNamePrefix
    What a test guest's computer name starts with. Any other computer is refused.

.EXAMPLE
    # On a guest, right after a restore:
    & 'C:\OutlookAI-Q5\Set-GuestClockHold.ps1' -Execute
    # On any machine:
    powershell.exe -NoProfile -File Testbed\guest\Set-GuestClockHold.ps1 -SelfTest
#>
[CmdletBinding()]
param(
    [switch]   $Execute,
    [switch]   $Verify,
    [switch]   $SelfTest,
    [string[]] $ExpectedUser = @('vmadmin'),
    [string]   $ExpectedComputerNamePrefix = 'OAI-'
)

$ErrorActionPreference = 'Stop'

# The calls, in C# 5 for the compiler of Windows PowerShell 5.1.
$ClockHoldSource = @'
using System;
using System.Runtime.InteropServices;

namespace OutlookAI.Testbed
{
    public static class ClockHold
    {
        [DllImport("kernel32.dll", SetLastError = true)]
        static extern bool GetSystemTimeAdjustment(out uint adjustment, out uint increment, out bool disabled);

        [DllImport("kernel32.dll", SetLastError = true)]
        static extern bool SetSystemTimeAdjustment(uint adjustment, bool disabled);

        [DllImport("kernel32.dll")]
        static extern IntPtr GetCurrentProcess();

        [DllImport("kernel32.dll", SetLastError = true)]
        static extern bool CloseHandle(IntPtr handle);

        [DllImport("advapi32.dll", SetLastError = true)]
        static extern bool OpenProcessToken(IntPtr process, uint access, out IntPtr token);

        [DllImport("advapi32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
        static extern bool LookupPrivilegeValue(string system, string name, out long luid);

        [StructLayout(LayoutKind.Sequential, Pack = 4)]
        struct TokenPrivileges { public uint Count; public long Luid; public uint Attributes; }

        [DllImport("advapi32.dll", SetLastError = true)]
        static extern bool AdjustTokenPrivileges(IntPtr token, bool disableAll, ref TokenPrivileges state, uint length, IntPtr previous, IntPtr returned);

        const uint TokenAdjustPrivileges = 0x20;
        const uint TokenQuery = 0x8;
        const uint PrivilegeEnabled = 0x2;
        const int NotAllAssigned = 1300;

        // The state: adjustment, increment and whether periodic adjustment is disabled - or throws.
        public static uint[] Read(out bool disabled)
        {
            uint adjustment, increment;
            if (!GetSystemTimeAdjustment(out adjustment, out increment, out disabled))
            {
                throw new InvalidOperationException("GetSystemTimeAdjustment failed, error " + Marshal.GetLastWin32Error());
            }
            return new uint[] { adjustment, increment };
        }

        // Periodic time adjustment enabled at the normal rate - the adjustment equal to the increment, so
        // the clock keeps its pace - after the right to change the system time is enabled. "" when done,
        // or why not.
        public static string Hold()
        {
            IntPtr token;
            if (!OpenProcessToken(GetCurrentProcess(), TokenAdjustPrivileges | TokenQuery, out token))
            {
                return "OpenProcessToken failed, error " + Marshal.GetLastWin32Error();
            }
            try
            {
                long luid;
                if (!LookupPrivilegeValue(null, "SeSystemtimePrivilege", out luid))
                {
                    return "LookupPrivilegeValue failed, error " + Marshal.GetLastWin32Error();
                }
                TokenPrivileges state = new TokenPrivileges();
                state.Count = 1;
                state.Luid = luid;
                state.Attributes = PrivilegeEnabled;
                if (!AdjustTokenPrivileges(token, false, ref state, 0, IntPtr.Zero, IntPtr.Zero))
                {
                    return "AdjustTokenPrivileges failed, error " + Marshal.GetLastWin32Error();
                }
                if (Marshal.GetLastWin32Error() == NotAllAssigned)
                {
                    return "this account may not change the system time here (SeSystemtimePrivilege not held - not elevated?)";
                }
            }
            finally
            {
                CloseHandle(token);
            }
            bool disabled;
            uint[] now = Read(out disabled);
            if (!SetSystemTimeAdjustment(now[1], false))
            {
                return "SetSystemTimeAdjustment failed, error " + Marshal.GetLastWin32Error();
            }
            return "";
        }
    }
}
'@

# ---- Pure decisions, which -SelfTest checks.

# The line for a state. Get-ClockHoldVerdict in Invoke-LiveTierOnGuest.ps1 reads it.
function Format-ClockHoldLine {
    param([long] $Adjustment, [long] $Increment, [bool] $Disabled)
    return "CLOCK-HOLD adjustment=$Adjustment increment=$Increment disabled=$Disabled"
}

# Whether a state holds the clock: periodic adjustment enabled, at the normal rate.
function Test-ClockHeld {
    param([long] $Adjustment, [long] $Increment, [bool] $Disabled)
    return ((-not $Disabled) -and $Increment -gt 0 -and $Adjustment -eq $Increment)
}

function Invoke-SelfTest {
    # Dot-sourced only here: on a guest this script is without that file, and never runs with -SelfTest.
    . (Join-Path $PSScriptRoot 'ScriptHelpers.ps1')
    Start-SelfTest
    Write-Host "Set-GuestClockHold.ps1 -SelfTest under PowerShell $($PSVersionTable.PSVersion). Reads the clock's adjustment once; changes nothing."

    Assert-SelfTestEqual 'the line the runner reads' 'CLOCK-HOLD adjustment=156250 increment=156250 disabled=False' (Format-ClockHoldLine 156250 156250 $false)
    Assert-SelfTestEqual 'and the state a frozen checkpoint holds' 'CLOCK-HOLD adjustment=156250 increment=156250 disabled=True' (Format-ClockHoldLine 156250 156250 $true)
    Assert-SelfTestEqual 'periodic adjustment on, at the normal rate, holds the clock' 'True' (Test-ClockHeld 156250 156250 $false)
    Assert-SelfTestEqual 'off - Windows free to set the clock from the hardware clock - does not' 'False' (Test-ClockHeld 156250 156250 $true)
    Assert-SelfTestEqual 'on at another rate does not: the clock would run fast or slow' 'False' (Test-ClockHeld 156000 156250 $false)
    Assert-SelfTestEqual 'nor a state that could not be read' 'False' (Test-ClockHeld 0 0 $false)

    # The calls compile under this PowerShell's compiler. Only reads.
    $read = ''
    try {
        if (-not ('OutlookAI.Testbed.ClockHold' -as [type])) { Add-Type -TypeDefinition $ClockHoldSource -ErrorAction Stop }
        $disabled = $false
        $now = [OutlookAI.Testbed.ClockHold]::Read([ref]$disabled)
        $read = Format-ClockHoldLine $now[0] $now[1] $disabled
        Write-Host "  this machine: $read"
    }
    catch { $read = "failed: $($_.Exception.Message)" }
    Assert-SelfTestEqual 'the calls compile, and this machine''s state reads' $true ($read -match '^CLOCK-HOLD adjustment=\d+ increment=[1-9]\d* disabled=(True|False)$')
    $own = [System.IO.File]::ReadAllText($PSCommandPath)
    $guardAt = $own.LastIndexOf('Assert-TestbedGuestIdentity -Why $GuestGuardWhy')
    Assert-SelfTestEqual 'the guest guard comes before the clock is touched' $true ($guardAt -gt 0 -and $guardAt -lt $own.LastIndexOf('[OutlookAI.Testbed.ClockHold]::Hold()'))

    return (Complete-SelfTest)
}

if ($SelfTest) { exit (Invoke-SelfTest) }

# ---- The guest.

# travels-alone: Invoke-LiveTierOnGuest.ps1 stages this checkout's copy beside the guest scripts of any commit.
# Copies of the functions in ScriptHelpers.ps1. Tools/Checks/check-powershell-51.ps1 fails when they differ.
function Test-GuestIdentity {
    param([string] $UserName, [string] $ComputerName, [string[]] $Users, [string] $Prefix)
    $userOk = $false
    foreach ($u in $Users) { if ($UserName -eq $u) { $userOk = $true } }
    $machineOk = [bool]($Prefix -and $ComputerName -and $ComputerName.StartsWith($Prefix, [System.StringComparison]::OrdinalIgnoreCase))
    return ($userOk -and $machineOk)
}

function Assert-TestbedGuestIdentity {
    param([string] $Why = 'This script changes Outlook or Windows on the machine it runs on. On a PC that somebody uses, that would be a real profile with real mail.')
    $users = @($script:ExpectedUser)
    $prefix = $script:ExpectedComputerNamePrefix
    if ($null -eq $prefix) { $prefix = 'OAI-' }
    if (Test-GuestIdentity -UserName $env:USERNAME -ComputerName $env:COMPUTERNAME -Users $users -Prefix $prefix) { return }
    throw ("REFUSING TO RUN.`n`n  logged on as : '{0}'          (allowed: {1})`n  computer name: '{2}'      (must start with: '{3}')`n`n{4}" -f $env:USERNAME, ($users -join ', '), $env:COMPUTERNAME, $prefix, $Why)
}

$GuestGuardWhy = @"
This script changes how Windows keeps the time of day on the whole machine: it stops Windows from
setting its clock from the hardware clock, which only a test guest with a frozen clock wants. The
testbed guests autologon as 'vmadmin' and are named 'OAI-...' (Testbed/host/New-AnswerFile.ps1). Do not
'fix' this by widening either default.
"@

Assert-TestbedGuestIdentity -Why $GuestGuardWhy
if (-not ('OutlookAI.Testbed.ClockHold' -as [type])) { Add-Type -TypeDefinition $ClockHoldSource -ErrorAction Stop }

function Show-ClockState {
    $disabled = $false
    $now = [OutlookAI.Testbed.ClockHold]::Read([ref]$disabled)
    Write-Host (Format-ClockHoldLine $now[0] $now[1] $disabled)
    if (Test-ClockHeld $now[0] $now[1] $disabled) { return 0 }
    return 1
}

if ($Execute) {
    $why = [OutlookAI.Testbed.ClockHold]::Hold()
    if ($why) {
        Write-Host "CLOCK-HOLD-FAILED $why"
        exit 1
    }
}
elseif (-not $Verify) {
    Write-Host 'Dry run: -Execute turns the hourly clock check off; -Verify reads the state. Reading it now:'
}
exit (Show-ClockState)
