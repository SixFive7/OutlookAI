#Requires -Version 5.1
<#
.SYNOPSIS
    Holds a frozen Outlook test guest's clock for a whole run: turns off Windows' own hourly check of
    the clock against the VM's hardware clock (240 (a), decided 2026-11-30).

.DESCRIPTION
    WHY (Docs/live-tier-on-the-vm.md section 4.5c). The Outlook test guests run with their clocks
    frozen (Q130): time synchronisation off, and every run restores a checkpoint whose clock stands
    just after the test data was built. With no time service in control, Windows keeps periodic time
    adjustment disabled, and then, in Microsoft's words, "the system may adjust the time of day using
    its own internal time synchronization mechanisms" - it compares its clock with the hardware clock
    once an hour, from one hour after boot, and corrects any gap over a minute. A VM's hardware clock
    follows the host's real time; a restore does not take it back. Every frozen checkpoint was taken
    less than an hour after its boot, so in any run longer than 38 minutes (the unindexed guest) or 54
    minutes (the indexed one) after the restore, the clock jumped about 46 days to the real date - the
    System log's "synchronized with the hardware clock", process 4 - and the guest left summer time
    with it. Stream K2's seven long hunts all met it.

    THE CALL, measured 2026-11-20 on OutlookAI-Unindexed2 from CP-16B-FROZEN-CLOCK: without it the
    clock jumped 43.6 minutes after the restore; with periodic time adjustment enabled at the normal
    rate right after the restore - SetSystemTimeAdjustment(increment, FALSE) - it did not jump in the
    52 minutes watched, past the moment it had, and kept the host's pace to 0.1 s. Microsoft documents
    that in that mode "the system will not interfere with the time adjustment scheme, and will not
    attempt to synchronize time of day on its own via other techniques". It is kernel memory only:
    every restore of the checkpoint undoes it, so Testbed/host/Invoke-LiveTierOnGuest.ps1 runs this
    after every restore of a frozen guest, and refuses to run the tests when it did not take.

      -Execute  Enables the time-change privilege, turns the check off and reads it back: the line
                CLOCK-HOLD adjustment=<n> increment=<n> disabled=False, and exit 0; any other state,
                or a call that failed (CLOCK-HOLD-FAILED <why>), exit 1. ELEVATED (session 0 over
                PowerShell Direct is): changing it needs the right to change the system time.
      -Verify   Read-only: the same line, and exit 0 when the check is off, 1 when it is on.
      -SelfTest Compiles the calls, reads the state once - read-only, nothing changed - and pins the
                line this script prints and how a state is judged.

.EXAMPLE
    # On a frozen guest, elevated, right after a restore (what the runner does at every run):
    & 'C:\OutlookAI-Q5\Set-GuestClockHold.ps1' -Execute
    # Anywhere:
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

# kernel32's time adjustment and advapi32's privilege calls, compiled once per process by Add-Type - on
# Windows PowerShell 5.1 the .NET Framework's own csc.exe, which speaks C# 5 (nothing installed:
# AGENTS.md, Dependencies).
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

# =============================================================================================
# PURE DECISIONS. -SelfTest pins them.
# =============================================================================================

# The line this script prints for a state - what Invoke-LiveTierOnGuest.ps1's Get-ClockHoldVerdict reads.
function Format-ClockHoldLine {
    param([long] $Adjustment, [long] $Increment, [bool] $Disabled)
    return "CLOCK-HOLD adjustment=$Adjustment increment=$Increment disabled=$Disabled"
}

# Whether a state holds the clock: periodic adjustment enabled, at the normal rate.
function Test-ClockHeld {
    param([long] $Adjustment, [long] $Increment, [bool] $Disabled)
    return ((-not $Disabled) -and $Increment -gt 0 -and $Adjustment -eq $Increment)
}

# The shared assertions (Q232 (1)): copies of ScriptHelpers.ps1's that Tools/Checks/check-powershell-51.ps1
# check 4 holds identical, since this script travels to the guest alone (the travels-alone line below says
# how). Change ScriptHelpers.ps1 first, then copy the change here.
function ConvertTo-SelfTestText {
    param($Value)

    if ($null -eq $Value) { return '<null>' }
    if ($Value -is [System.Array]) {
        $parts = @()
        foreach ($item in $Value) { $parts += (ConvertTo-SelfTestText $item) }
        return '[' + ($parts -join ', ') + ']'
    }
    return [string] $Value
}

function Get-SelfTestUnreadableType {
    param($Value)

    if ($null -eq $Value -or $Value -is [string]) { return $null }
    if ($Value -is [System.Array]) {
        foreach ($item in $Value) {
            $type = Get-SelfTestUnreadableType $item
            if ($null -ne $type) { return $type }
        }
        return $null
    }
    if ($Value -is [System.Collections.IEnumerable]) { return $Value.GetType().ToString() }
    return $null
}

function Test-SelfTestSame {
    param($Expected, $Actual)

    if ($null -eq $Expected -or $null -eq $Actual) { return ($null -eq $Expected -and $null -eq $Actual) }
    $expectedIsArray = $Expected -is [System.Array]
    $actualIsArray = $Actual -is [System.Array]
    if ($expectedIsArray -or $actualIsArray) {
        if (-not ($expectedIsArray -and $actualIsArray) -or $Expected.Length -ne $Actual.Length) { return $false }
        for ($i = 0; $i -lt $Expected.Length; $i++) {
            if (-not (Test-SelfTestSame $Expected[$i] $Actual[$i])) { return $false }
        }
        return $true
    }
    return [string]::Equals([string] $Expected, [string] $Actual, [System.StringComparison]::Ordinal)
}

function Get-SelfTestMismatch {
    param($Expected, $Actual)

    $type = Get-SelfTestUnreadableType $Expected
    if ($null -ne $type) { return "the expected value holds a $type, whose text does not show what it holds: compare its items, or its count" }
    $type = Get-SelfTestUnreadableType $Actual
    if ($null -ne $type) { return "the actual value holds a $type, whose text does not show what it holds: compare its items, or its count" }
    if (Test-SelfTestSame $Expected $Actual) { return $null }

    $expectedText = ConvertTo-SelfTestText $Expected
    $actualText = ConvertTo-SelfTestText $Actual
    if ($expectedText -eq '') { $expectedText = "''" }
    if ($actualText -eq '') { $actualText = "''" }
    $mismatch = "expected $expectedText, got $actualText"
    if ([string]::Equals($expectedText, $actualText, [System.StringComparison]::Ordinal)) {
        $mismatch += ' - written alike, but not the same value: $null, a string and an array never are, and an array is compared item by item'
    }
    return $mismatch
}

function Start-SelfTest {
    $script:SelfTestChecks = 0
    $script:SelfTestFailures = @()
}

function Write-SelfTestResult {
    param([string] $What, $Mismatch)

    $script:SelfTestChecks++
    if ($null -eq $Mismatch) {
        Write-Host ('  OK   {0}' -f $What)
        return
    }
    $script:SelfTestFailures += "$What : $Mismatch"
    Write-Host ('  FAIL {0} - {1}' -f $What, $Mismatch)
}

function Assert-SelfTestEqual {
    param([string] $What, $Expected, $Actual)
    Write-SelfTestResult $What (Get-SelfTestMismatch $Expected $Actual)
}

function Complete-SelfTest {
    param([string] $Note)

    $failures = @()
    if ($null -ne $script:SelfTestFailures) { $failures = @($script:SelfTestFailures) }
    $checks = 0
    if ($null -ne $script:SelfTestChecks) { $checks = [int] $script:SelfTestChecks }
    if ($null -eq $script:SelfTestChecks) { $failures += 'the self-test never started its tally (Start-SelfTest)' }
    elseif ($checks -eq 0) { $failures += 'no assertion ran' }

    $line = '{0} assertion(s), {1} failure(s)' -f $checks, $failures.Count
    if ($Note) { $line += '; ' + $Note }
    Write-Host ''
    Write-Host ($line + '.')
    foreach ($failure in $failures) { Write-Host ('  FAILED: {0}' -f $failure) }
    if ($failures.Count -gt 0) { return 1 }
    return 0
}

function Invoke-SelfTest {
    Start-SelfTest
    Write-Host "Set-GuestClockHold.ps1 -SelfTest under PowerShell $($PSVersionTable.PSVersion). Reads the clock's adjustment once; changes nothing."

    Assert-SelfTestEqual 'the line the runner reads' 'CLOCK-HOLD adjustment=156250 increment=156250 disabled=False' (Format-ClockHoldLine 156250 156250 $false)
    Assert-SelfTestEqual 'and the state a frozen checkpoint holds' 'CLOCK-HOLD adjustment=156250 increment=156250 disabled=True' (Format-ClockHoldLine 156250 156250 $true)
    Assert-SelfTestEqual 'periodic adjustment on, at the normal rate, holds the clock' 'True' (Test-ClockHeld 156250 156250 $false)
    Assert-SelfTestEqual 'off - Windows free to set the clock from the hardware clock - does not' 'False' (Test-ClockHeld 156250 156250 $true)
    Assert-SelfTestEqual 'on at another rate does not: the clock would run fast or slow' 'False' (Test-ClockHeld 156000 156250 $false)
    Assert-SelfTestEqual 'nor a state that could not be read' 'False' (Test-ClockHeld 0 0 $false)

    # The calls compile under this PowerShell's compiler, and the state reads - read-only.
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

# =============================================================================================
# THE GUEST.
# =============================================================================================

# travels-alone: Invoke-LiveTierOnGuest.ps1 stages THIS checkout's copy beside any commit's guest scripts.
# The guest guard: Test-GuestIdentity and Assert-TestbedGuestIdentity, copies of ScriptHelpers.ps1's that
# Tools/Checks/check-powershell-51.ps1 check 4 holds identical, then what this script would have done elsewhere.
function Test-GuestIdentity {
    param([string] $UserName, [string] $ComputerName, [string[]] $Users, [string] $Prefix)
    $userOk = $false
    foreach ($u in $Users) { if ($UserName -eq $u) { $userOk = $true } }
    $machineOk = [bool]($Prefix -and $ComputerName -and $ComputerName.StartsWith($Prefix, [System.StringComparison]::OrdinalIgnoreCase))
    return ($userOk -and $machineOk)
}

function Assert-TestbedGuestIdentity {
    param([string] $Why)
    $users = @($script:ExpectedUser)
    $prefix = [string]$script:ExpectedComputerNamePrefix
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
