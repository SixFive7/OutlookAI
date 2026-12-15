#Requires -Version 5.1
<#
.SYNOPSIS
    Starts Outlook in the guest's interactive session WITHOUT elevation - the only Outlook that
    feeds the Windows Search index - on a named profile, and returns once its main window is up.

.DESCRIPTION
    RUN ON THE GUEST, from the elevated PowerShell Direct session (session 0) as the autologon
    account. Windows PowerShell 5.1. Starts Outlook and nothing else: it reads no mail item, holds
    no COM reference, and never quits or kills Outlook - Testbed/host/Restart-Guest.ps1 closes it.

    WHY IT EXISTS. Measured on OutlookAI-Indexed, 2026-09-24 (Docs/live-tier-on-the-vm.md section
    8 item 22): an ELEVATED Outlook does not use Windows Search at all - it never adds itself to the
    crawl scope, never pushes a store's items to the indexer, loads no Search proxy, and reports
    Store.IsInstantSearchEnabled = False. The same Outlook started NOT elevated registers within
    seconds and pushes every item of the stores its profile opens. Testbed/guest/
    Register-InteractiveTask.ps1 - the testbed's route into session 1 - registered every task at
    RunLevel Highest, so everything it started was elevated; that is why the indexed guest sat with
    an empty index for nine days. (It takes -RunLevel Limited since 2026-09-24, and the live tier
    runs at it; Highest is still its default.) This script is the other route: a one-shot
    interactive task at RunLevel LIMITED, the filtered token a user double-clicking Outlook gets.

    USE. Step 8c of Testbed/README.md section 1: with the crawl scope already set
    (Set-OutlookIndexingDisabled.ps1 -Enable -Execute), start Outlook here once per profile and let
    Set-OutlookIndexingDisabled.ps1 -Verify -WaitMinutes say when the crawl has finished.

    WHAT IT CHECKS. Refuses if Outlook is already running - a running Outlook's integrity level is
    whatever started it, and quitting it is Restart-Guest.ps1's job, not this script's. Refuses a
    profile that does not exist under HKCU\...\Outlook\Profiles (Outlook would otherwise raise its
    profile picker on an unattended desktop). Afterwards it reads the new OUTLOOK.EXE's token and
    FAILS if it came up elevated after all, because then nothing this script exists for happened.

    THE GUARD. The autologon account and the OAI- computer-name prefix, as in every guest script
    that changes Outlook's state.

.PARAMETER Profile
    The Outlook profile to open, exactly as named under HKCU\Software\Microsoft\Office\16.0\Outlook\Profiles.

.PARAMETER MaxMinutes
    How long to wait for Outlook's main window: 20 minutes since 2026-11-18. The indexed guests' Outlook
    took 94 to 585 s to show it on 2026-11-17, and more than the old 10 minutes in all eight runs that
    started it between 03:49 and 05:16 host time on 2026-11-18, while the host's processors were saturated and the
    unindexed guests' Outlook took 13 to 45 s instead of 6. When the time runs out the starter says what
    Outlook was doing: its processor time, how much of it fell in the wait's last minute, and its visible
    windows - so a slow start can be told from a blocked one.

    EVERY WAIT HERE RUNS ON A MONOTONIC CLOCK (Stopwatch), never on the wall clock: on a frozen-clock guest
    the wall clock has twice moved far ahead in the middle of a run (Docs/live-tier-on-the-vm.md section
    4.5), which would end a wall-clock wait early.

.PARAMETER MinUptimeSeconds
    Start Outlook only once the guest has been up this long; 0, the default, starts it at once. The
    Exchange VM's runs pass 240: there an Outlook started within about two minutes of a boot raised the
    Object Model Guard prompt on the first out-of-process address read although Security Center read
    Defender up to date, and one started later did not (measured 2026-11-17; the maintainer keeps the
    Defender preflight as the only remedy, no auto-approve policy - Q139 (a)).

    OFFICE'S ACTIVATION WIZARD. On a guest past Office's 30-day activation grace (Testbed/MEDIA.md, "The
    licence clocks") every start with a window raises the modal "Microsoft Office Activation Wizard",
    and the Explorer window does not open until it is closed. The starter closes it with its own Close
    button - WM_CLOSE to that one window if the button cannot be pressed - never anything else on it,
    and says so: an ACTIVATION-WIZARD-DISMISSED line per dismissal, and ACTIVATION-WIZARD-DISMISSALS
    <n> at the end, which Testbed/host/Invoke-LiveTierOnGuest.ps1 records in its summary. A wizard that
    will not close fails the start.

.PARAMETER SelfTest
    Pure: checks the task definition this script builds (Interactive, RunLevel LIMITED, the profile
    passed through quoting intact) and the refusal texts. No task, no process, any machine.

.EXAMPLE
    .\Start-OutlookUnelevated.ps1 -Profile CorpusProfile
    .\Start-OutlookUnelevated.ps1 -Profile OutlookAI-Tier
    .\Start-OutlookUnelevated.ps1 -SelfTest
#>
[CmdletBinding()]
param(
    [string]   $Profile,
    [int]      $MaxMinutes = 20,
    [int]      $MinUptimeSeconds = 0,
    [string[]] $ExpectedUser = @('vmadmin'),
    [string]   $ExpectedComputerNamePrefix = 'OAI-',
    [string]   $OutlookExe = 'C:\Program Files\Microsoft Office\root\Office16\OUTLOOK.EXE',
    [string]   $JobRoot = 'C:\OutlookAI-Q5\jobs',
    [switch]   $SelfTest
)

$ErrorActionPreference = 'Stop'
$TaskName = 'OutlookAI-Unelevated'

# Office's nag once its activation grace has run out (Testbed/MEDIA.md, "The licence clocks"): a modal
# window of OUTLOOK.EXE with exactly this title, which keeps the Explorer window from opening until it
# is closed. Measured on OutlookAI-Exchange, 2026-11-17 - 45 days after Office was installed there,
# 15 past its 30-day grace.
$ActivationWizardTitle = 'Microsoft Office Activation Wizard'

# The starter's window walks, compiled after Core's window calls (NativeWindows.cs) in the starter's one Add-Type
# (Q171 (c)); the self-test compiles them too.
$script:UnelevatedWinSource = @'
using System; using System.Text; using System.Runtime.InteropServices; using OutlookAI.Core.AddIn;
public static class OaiUnelevatedWin {
    // EnumWindows, GetWindowThreadProcessId, GetClassNameW, IsWindowVisible and IsWindow are Core's
    // (NativeWindows.cs, compiled after this source - Q171 (c)).
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetWindowText(IntPtr h, StringBuilder sb, int max);
    [DllImport("user32.dll")] static extern bool PostMessage(IntPtr h, uint m, IntPtr w, IntPtr l);
    public static string Explorer(uint pid) {
        string found = null;
        NativeWindows.EnumWindows(delegate (IntPtr h, IntPtr l) {
            uint p; NativeWindows.GetWindowThreadProcessId(h, out p);
            if (p != pid || !NativeWindows.IsWindowVisible(h)) return true;
            StringBuilder c = new StringBuilder(256); NativeWindows.GetClassNameW(h, c, 256);
            if (c.ToString() != "rctrl_renwnd32") return true;
            StringBuilder t = new StringBuilder(512); GetWindowText(h, t, 512);
            found = t.ToString(); return false;
        }, IntPtr.Zero);
        return found;
    }
    public static string[] Visible(uint pid) {
        System.Collections.Generic.List<string> found = new System.Collections.Generic.List<string>();
        NativeWindows.EnumWindows(delegate (IntPtr h, IntPtr l) {
            uint p; NativeWindows.GetWindowThreadProcessId(h, out p);
            if (p != pid || !NativeWindows.IsWindowVisible(h)) return true;
            StringBuilder c = new StringBuilder(256); NativeWindows.GetClassNameW(h, c, 256);
            StringBuilder t = new StringBuilder(512); GetWindowText(h, t, 512);
            found.Add("class " + c.ToString() + ", title '" + t.ToString() + "'");
            return found.Count < 10;
        }, IntPtr.Zero);
        return found.ToArray();
    }
    public static IntPtr Titled(uint pid, string title) {
        IntPtr found = IntPtr.Zero;
        NativeWindows.EnumWindows(delegate (IntPtr h, IntPtr l) {
            uint p; NativeWindows.GetWindowThreadProcessId(h, out p);
            if (p != pid || !NativeWindows.IsWindowVisible(h)) return true;
            StringBuilder t = new StringBuilder(512); GetWindowText(h, t, 512);
            if (t.ToString() != title) return true;
            found = h; return false;
        }, IntPtr.Zero);
        return found;
    }
    public static string ClassOf(IntPtr h) { StringBuilder c = new StringBuilder(256); NativeWindows.GetClassNameW(h, c, 256); return c.ToString(); }
    public static bool Shown(IntPtr h) { return NativeWindows.IsWindow(h) && NativeWindows.IsWindowVisible(h); }
    public static bool PostClose(IntPtr h) { return PostMessage(h, 0x0010, IntPtr.Zero, IntPtr.Zero); }
}
'@

# travels-alone: it needs Core's NativeWindows.cs staged beside it, as Invoke-LiveTierOnGuest.ps1 stages it, wherever a run starts it from.
# Get-NativeWindowsSource, a copy of ScriptHelpers.ps1's that Tools/Checks/check-powershell-51.ps1 check 4 holds identical.
function Get-NativeWindowsSource {
    foreach ($candidate in @((Join-Path $PSScriptRoot 'NativeWindows.cs'), (Join-Path $PSScriptRoot '..\..\McpServer\OutlookAI.Core\AddIn\NativeWindows.cs'))) {
        if (Test-Path -LiteralPath $candidate) { return [System.IO.File]::ReadAllText($candidate) }
    }
    throw "NativeWindows.cs is neither beside $PSScriptRoot nor in this checkout's McpServer\OutlookAI.Core\AddIn: stage it with the guest scripts, as Invoke-LiveTierOnGuest.ps1 does."
}

# The script the task runs, in session 1, at RunLevel Limited: start Outlook on the profile, then
# wait until its Explorer window (class rctrl_renwnd32) is visible. Office's activation wizard, if
# it comes up, is closed by its own Close button - WM_CLOSE to that window alone if the button cannot
# be pressed - and every dismissal is a line of the result. Writes result.txt last.
function New-StarterScript([string] $Exe, [string] $ProfileName, [int] $Minutes, [string] $ResultPath) {
    $p = $ProfileName.Replace("'", "''")
    $e = $Exe.Replace("'", "''")
    $r = $ResultPath.Replace("'", "''")
    $w = $ActivationWizardTitle.Replace("'", "''")
    return @"
`$ErrorActionPreference = 'Stop'
`$lines = New-Object System.Collections.Generic.List[string]
try {
    if (-not ('OaiUnelevatedWin' -as [type])) {
        Add-Type -TypeDefinition @'
$($script:UnelevatedWinSource + "`n" + (Get-NativeWindowsSource))
'@
    }
    function Close-ActivationWizard([IntPtr] `$h, [System.Diagnostics.Stopwatch] `$clock) {
        `$cls = [OaiUnelevatedWin]::ClassOf(`$h)
        `$how = `$null
        try {
            Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes
            `$ae = [System.Windows.Automation.AutomationElement]
            `$button = New-Object System.Windows.Automation.AndCondition((New-Object System.Windows.Automation.PropertyCondition(`$ae::ControlTypeProperty, [System.Windows.Automation.ControlType]::Button)), (New-Object System.Windows.Automation.PropertyCondition(`$ae::NameProperty, 'Close')))
            `$close = `$ae::FromHandle(`$h).FindFirst([System.Windows.Automation.TreeScope]::Descendants, `$button)
            if (`$close) { `$close.GetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern).Invoke(); `$how = 'its Close button' }
        }
        catch { `$how = `$null }
        `$closing = [System.Diagnostics.Stopwatch]::StartNew()
        while (`$how -and [OaiUnelevatedWin]::Shown(`$h) -and `$closing.Elapsed.TotalSeconds -lt 10) { Start-Sleep -Milliseconds 500 }
        if ([OaiUnelevatedWin]::Shown(`$h)) {
            [void][OaiUnelevatedWin]::PostClose(`$h)
            `$how = 'WM_CLOSE to that window' + `$(if (`$how) { ' (its Close button did not close it)' } else { ' (no Close button could be pressed)' })
            `$closing.Restart()
            while ([OaiUnelevatedWin]::Shown(`$h) -and `$closing.Elapsed.TotalSeconds -lt 10) { Start-Sleep -Milliseconds 500 }
        }
        if ([OaiUnelevatedWin]::Shown(`$h)) { return ('ACTIVATION-WIZARD-STUCK {0:N0} s: class {1} - neither its Close button nor WM_CLOSE closed it' -f `$clock.Elapsed.TotalSeconds, `$cls) }
        return ('ACTIVATION-WIZARD-DISMISSED {0:N0} s: class {1}, by {2}' -f `$clock.Elapsed.TotalSeconds, `$cls, `$how)
    }
    # The wall clock only names the moment; every interval is the stopwatch's.
    `$t0 = Get-Date
    `$clock = [System.Diagnostics.Stopwatch]::StartNew()
    Start-Process -FilePath '$e' -ArgumentList @('/profile', '"$p"') | Out-Null
    `$lines.Add(('started OUTLOOK.EXE /profile "{0}" at {1:HH:mm:ss}' -f '$p', `$t0))
    `$window = `$null
    `$wizards = 0
    `$lastMinute = `$null
    while (`$clock.Elapsed.TotalMinutes -lt $Minutes) {
        `$o = Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue | Select-Object -First 1
        if (`$o) {
            `$h = [OaiUnelevatedWin]::Titled([uint32]`$o.Id, '$w')
            if (`$h -ne [IntPtr]::Zero -and `$wizards -lt 5) { `$wizards++; `$lines.Add((Close-ActivationWizard `$h `$clock)) }
            `$window = [OaiUnelevatedWin]::Explorer([uint32]`$o.Id); if (`$window) { break }
            # Outlook's processor time as the wait's last minute begins, to tell a busy start from a blocked one.
            if (`$null -eq `$lastMinute -and `$clock.Elapsed.TotalMinutes -ge ($Minutes - 1)) {
                `$lastMinute = [pscustomobject]@{ Seconds = `$clock.Elapsed.TotalSeconds; Cpu = `$(try { `$o.TotalProcessorTime.TotalSeconds } catch { `$null }) }
            }
        }
        Start-Sleep -Seconds 3
    }
    if (`$window) {
        `$lines.Add(('EXPLORER-UP {0:N0} s: {1}' -f `$clock.Elapsed.TotalSeconds, `$window))
        # A wizard raised just after the Explorer window is closed the same way.
        Start-Sleep -Seconds 5
        `$h = [OaiUnelevatedWin]::Titled([uint32]`$o.Id, '$w')
        if (`$h -ne [IntPtr]::Zero -and `$wizards -lt 5) { `$wizards++; `$lines.Add((Close-ActivationWizard `$h `$clock)) }
    }
    else {
        `$lines.Add('NO-EXPLORER within $Minutes min')
        # What Outlook was doing when the time ran out: still working (processor time rising in the last
        # minute) or blocked (a window in front of the Explorer, or no processor time at all).
        try {
            `$o = Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue | Select-Object -First 1
            if (`$o) {
                `$cpu = `$o.TotalProcessorTime.TotalSeconds
                `$recent = if (`$lastMinute -and `$null -ne `$lastMinute.Cpu) { ', {0:N1} s of it in the last {1:N0} s' -f (`$cpu - `$lastMinute.Cpu), (`$clock.Elapsed.TotalSeconds - `$lastMinute.Seconds) } else { '' }
                `$shown = @([OaiUnelevatedWin]::Visible([uint32]`$o.Id))
                `$lines.Add(('OUTLOOK-AT-TIMEOUT pid {0}: {1:N1} s of processor time in {2:N0} s{3}; working set {4:N0} MB; {5} visible window(s)' -f `$o.Id, `$cpu, `$clock.Elapsed.TotalSeconds, `$recent, (`$o.WorkingSet64 / 1MB), `$shown.Count))
                foreach (`$w in `$shown) { `$lines.Add('OUTLOOK-WINDOW ' + `$w) }
            }
            else { `$lines.Add('OUTLOOK-AT-TIMEOUT no OUTLOOK.EXE is running') }
        }
        catch { `$lines.Add('OUTLOOK-AT-TIMEOUT could not be read: ' + `$_.Exception.Message) }
    }
}
catch { `$lines.Add('STARTER FAILED: ' + `$_.Exception.Message) }
finally { Set-Content -LiteralPath '$r' -Value `$lines -Encoding UTF8 }
"@
}

# How long to wait before starting Outlook so that the guest has been up -MinUptimeSeconds. Measured on
# OutlookAI-Exchange, 2026-11-17: an Outlook started 38 s and 79 s after a boot put the Object Model Guard's
# Allow/Deny prompt in front of the first out-of-process address read, with Security Center reading Defender
# up to date (productState 0x061100) before the start; one started 2 min and 8 min after a boot did not. Pure.
function Get-UptimeWait([double] $UptimeSeconds, [int] $MinUptimeSeconds) {
    if ($MinUptimeSeconds -le 0 -or $UptimeSeconds -ge $MinUptimeSeconds) { return 0 }
    return [int][Math]::Ceiling($MinUptimeSeconds - $UptimeSeconds)
}

# What the starter's result says about Office's activation wizard: how many times it was dismissed,
# and whether one stayed up. Pure, so -SelfTest pins it.
function Get-ActivationWizardTally([string[]] $Lines) {
    $all = @($Lines | Where-Object { $null -ne $_ })
    return [pscustomobject]@{
        Dismissed = @($all | Where-Object { $_ -match '^ACTIVATION-WIZARD-DISMISSED ' }).Count
        Stuck     = @($all | Where-Object { $_ -match '^ACTIVATION-WIZARD-STUCK ' }).Count
    }
}

function Get-TaskDefinitionText {
    # What Register-ScheduledTask is given, as text, so -SelfTest can pin it without registering.
    return "LogonType=Interactive RunLevel=Limited Hidden=True Action=powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -WindowStyle Hidden -File <job>\start.ps1"
}

# Whether a process's token is elevated: a copy of ScriptHelpers.ps1's, which check 4 of
# Tools/Checks/check-powershell-51.ps1 holds identical - this script travels alone (above) - and here,
# above the -SelfTest dispatch, so that the self-test reads a real token with it.
function Get-ProcessElevation {
    param([Parameter(Mandatory = $true)] [int] $ProcessId)
    if (-not ('OaiProcessToken' -as [type])) {
        Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public static class OaiProcessToken {
    [DllImport("kernel32.dll", SetLastError = true)] static extern IntPtr OpenProcess(uint access, bool inherit, int pid);
    [DllImport("advapi32.dll", SetLastError = true)] static extern bool OpenProcessToken(IntPtr process, uint access, out IntPtr token);
    [DllImport("advapi32.dll", SetLastError = true)] static extern bool GetTokenInformation(IntPtr token, int infoClass, out int info, int length, out int returned);
    [DllImport("kernel32.dll")] static extern bool CloseHandle(IntPtr handle);
    public static int Elevation(int pid) {
        IntPtr process = OpenProcess(0x1000, false, pid);
        if (process == IntPtr.Zero) return -1;
        try {
            IntPtr token;
            if (!OpenProcessToken(process, 0x0008, out token)) return -1;
            try {
                int elevated; int returned;
                if (!GetTokenInformation(token, 20, out elevated, 4, out returned)) return -1;
                return elevated != 0 ? 1 : 0;
            } finally { CloseHandle(token); }
        } finally { CloseHandle(process); }
    }
}
'@
    }
    return [OaiProcessToken]::Elevation($ProcessId)
}

# The shared assertions (Q232 (1)): copies of ScriptHelpers.ps1's that Tools/Checks/check-powershell-51.ps1
# check 4 holds identical, since this script travels to the guest alone (the travels-alone line above says
# how). Change ScriptHelpers.ps1 first, then copy the change here.
function Get-SelfTestConditionMismatch {
    param($Condition)

    if ($Condition -is [bool]) {
        if ($Condition) { return $null }
        return 'expected True, got False'
    }
    $kind = 'nothing'
    if ($null -ne $Condition) { $kind = 'a ' + $Condition.GetType().ToString() }
    return "expected True, got $kind, which is no bool: a condition is a comparison or a test that gives one"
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

function Assert-SelfTestTrue {
    param([string] $What, $Condition)
    Write-SelfTestResult $What (Get-SelfTestConditionMismatch $Condition)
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
    # The token read the verdict below rests on, against a real token: this process's own reads elevated
    # or not, never "unreadable", and process 0, the idle process, which OpenProcess refuses, reads -1.
    $own = Get-ProcessElevation -ProcessId $PID
    Assert-SelfTestTrue "the token read: this process's own token reads 0 or 1 ($own), not -1" (@(0, 1) -contains $own)
    Assert-SelfTestTrue 'and a process it cannot open reads -1, unreadable' ((Get-ProcessElevation -ProcessId 0) -eq -1)
    $text = New-StarterScript -Exe 'C:\Program Files\Microsoft Office\root\Office16\OUTLOOK.EXE' -ProfileName "Corp'o Profile" -Minutes 7 -ResultPath 'C:\x\result.txt'
    $errors = $null
    [void][System.Management.Automation.Language.Parser]::ParseInput($text, [ref] $null, [ref] $errors)
    Assert-SelfTestTrue 'the starter script parses' (@($errors).Count -eq 0)
    Assert-SelfTestTrue 'the profile name reaches Start-Process quoted, apostrophe escaped' ($text -match [regex]::Escape("'""Corp''o Profile""'"))
    Assert-SelfTestTrue 'the starter waits for the Explorer window class' ($text -match 'rctrl_renwnd32')
    Assert-SelfTestTrue 'the starter writes its result last, in a finally' ($text -match 'finally \{ Set-Content -LiteralPath')
    Assert-SelfTestTrue 'the starter never quits or kills Outlook' (-not ($text -match '(?i)(\.Quit\(|Stop-Process|taskkill|\.Kill\()'))
    Assert-SelfTestTrue 'the starter makes no COM call' (-not ($text -match '(?i)(GetActiveObject|New-Object\s+-ComObject)'))
    Assert-SelfTestTrue 'the starter looks for Office''s activation wizard by its exact title' ($text -match [regex]::Escape("Titled([uint32]`$o.Id, 'Microsoft Office Activation Wizard')") -and $text -match [regex]::Escape('if (t.ToString() != title) return true;'))
    Assert-SelfTestTrue 'it presses the wizard''s Close button - never Change Product Key or a link' ($text -match [regex]::Escape("NameProperty, 'Close')") -and -not ($text -match '(?i)(Change Product Key|Learn more|Hyperlink)'))
    Assert-SelfTestTrue 'WM_CLOSE goes only to the wizard''s own window, and only when the button did not close it' (@([regex]::Matches($text, 'PostClose\(')).Count -eq 2 -and $text -match [regex]::Escape('if ([OaiUnelevatedWin]::Shown($h)) {') -and $text -match [regex]::Escape('[void][OaiUnelevatedWin]::PostClose($h)'))
    Assert-SelfTestTrue 'every dismissal, and a wizard that stayed up, is a line of the result' ($text -match 'ACTIVATION-WIZARD-DISMISSED' -and $text -match 'ACTIVATION-WIZARD-STUCK')
    Assert-SelfTestTrue 'a wizard raised again is dismissed at most five times' (@([regex]::Matches($text, [regex]::Escape('$wizards -lt 5'))).Count -eq 2)
    Assert-SelfTestTrue 'the starter times its waits on a stopwatch, never on the wall clock' ($text -match [regex]::Escape('$clock.Elapsed.TotalMinutes -lt 7') -and $text -match [regex]::Escape('$closing.Elapsed.TotalSeconds -lt 10') -and -not ($text -match [regex]::Escape('(Get-Date) -')) -and -not ($text -match [regex]::Escape('(Get-Date).Add')))
    Assert-SelfTestTrue 'when the time runs out it reports Outlook''s processor time, its last minute and its visible windows' ($text -match 'OUTLOOK-AT-TIMEOUT pid' -and $text -match 'OUTLOOK-AT-TIMEOUT no OUTLOOK.EXE' -and $text -match [regex]::Escape("OUTLOOK-WINDOW ' + `$w") -and $text -match [regex]::Escape('$o.TotalProcessorTime.TotalSeconds') -and $text -match [regex]::Escape('[OaiUnelevatedWin]::Visible([uint32]$o.Id)'))
    $tally = Get-ActivationWizardTally @('started OUTLOOK.EXE', 'ACTIVATION-WIZARD-DISMISSED 270 s: class NUIDialog, by its Close button', 'EXPLORER-UP 277 s: Inbox')
    Assert-SelfTestTrue 'the tally counts one dismissal and nothing stuck' ($tally.Dismissed -eq 1 -and $tally.Stuck -eq 0)
    $tally = Get-ActivationWizardTally @('ACTIVATION-WIZARD-STUCK 40 s: class X - neither', 'NO-EXPLORER within 10 min')
    Assert-SelfTestTrue 'and a wizard that stayed up as stuck' ($tally.Dismissed -eq 0 -and $tally.Stuck -eq 1)
    Assert-SelfTestTrue 'and no wizard at all as nothing' ((Get-ActivationWizardTally @('EXPLORER-UP 3 s: Inbox')).Dismissed -eq 0 -and (Get-ActivationWizardTally @()).Stuck -eq 0)
    Assert-SelfTestTrue 'a guest up 79 s waits 161 s more for a 240 s minimum' ((Get-UptimeWait 79 240) -eq 161)
    Assert-SelfTestTrue 'a guest up longer than the minimum does not wait' ((Get-UptimeWait 480 240) -eq 0)
    Assert-SelfTestTrue 'no minimum, no wait - the default, for every guest but the Exchange VM' ((Get-UptimeWait 5 0) -eq 0)
    Assert-SelfTestTrue 'the task definition is Interactive and LIMITED' ((Get-TaskDefinitionText) -match 'LogonType=Interactive RunLevel=Limited')
    Assert-SelfTestTrue 'the starter carries Core''s window calls after its own' ($text.Contains('public static partial class NativeWindows') -and $text.IndexOf('public static class OaiUnelevatedWin') -lt $text.IndexOf('public static partial class NativeWindows'))
    $compiled = $true
    try { if (-not ('OaiUnelevatedWin' -as [type])) { Add-Type -TypeDefinition ($script:UnelevatedWinSource + "`n" + (Get-NativeWindowsSource)) } } catch { $compiled = $false; Write-Host "  compile error: $($_.Exception.Message)" }
    Assert-SelfTestTrue 'and the two compile together in this shell' ($compiled -and [bool]('OaiUnelevatedWin' -as [type]))
    # Read off the PARSED file, so the text of this check cannot count as a use of what it forbids.
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($PSCommandPath, [ref] $null, [ref] $null)
    $levels = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'New-ScheduledTaskPrincipal' }, $true) | ForEach-Object {
            $els = @($_.CommandElements | ForEach-Object { $_.Extent.Text })
            $i = [Array]::IndexOf($els, '-RunLevel'); if ($i -ge 0 -and $i + 1 -lt $els.Count) { $els[$i + 1] } else { '<none>' } })
    Assert-SelfTestTrue 'this file builds exactly one task principal' ($levels.Count -eq 1)
    Assert-SelfTestTrue 'and it is RunLevel Limited - never Highest' ((@($levels) -join ',') -eq 'Limited')
    $ast2 = [System.Management.Automation.Language.Parser]::ParseFile($PSCommandPath, [ref] $null, [ref] $null)
    $defined = @{}
    foreach ($fd in $ast2.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true)) { $defined[$fd.Name] = $true }
    $unknown = @()
    foreach ($cmd in $ast2.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true)) {
        $name = $cmd.GetCommandName()
        if (-not $name -or $defined.ContainsKey($name)) { continue }
        if (Get-Command -Name $name -ErrorAction SilentlyContinue) { continue }
        $unknown += "$name (line $($cmd.Extent.StartLineNumber))"
    }
    Assert-SelfTestTrue ('every command this file calls exists' + $(if ($unknown.Count) { ': MISSING ' + ($unknown -join ', ') } else { '' })) ($unknown.Count -eq 0)
    $wallClockWaits = @($ast2.FindAll({ param($n) $n -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and $n.Expression.Extent.Text -eq '(Get-Date)' -and @('AddMinutes', 'AddSeconds') -contains $n.Member.Extent.Text }, $true))
    Assert-SelfTestTrue 'no wait in this file runs on the wall clock' ($wallClockWaits.Count -eq 0)
    $maxDefault = @($ast2.FindAll({ param($n) $n -is [System.Management.Automation.Language.ParameterAst] -and $n.Name.VariablePath.UserPath -eq 'MaxMinutes' }, $true) | ForEach-Object { $_.DefaultValue.Extent.Text })
    Assert-SelfTestTrue 'Outlook gets 20 minutes to show its window by default' ((@($maxDefault) -join ',') -eq '20')
    exit (Complete-SelfTest)
}

if ($SelfTest) { Invoke-SelfTest }

if (-not $Profile) { throw '-Profile is mandatory: name the Outlook profile to open.' }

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
This script registers a scheduled task that starts Outlook on this machine's desktop: that belongs on a
test guest, never on a machine with real mail on it.
"@
Assert-TestbedGuestIdentity -Why $GuestGuardWhy

$running = @(Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue)
if ($running.Count -gt 0) {
    Write-Host "REFUSING: OUTLOOK.EXE is already running (pid $(($running | ForEach-Object { $_.Id }) -join ', ')). Its integrity level is whatever started it."
    Write-Host 'Close it with Testbed/host/Restart-Guest.ps1 -VMName <guest> -Execute, then run this again.'
    exit 2
}
$profileKey = "HKCU:\Software\Microsoft\Office\16.0\Outlook\Profiles\$Profile"
if (-not (Test-Path -LiteralPath $profileKey)) {
    Write-Host "REFUSING: there is no Outlook profile named '$Profile' ($profileKey). Outlook would raise its profile picker on an unattended desktop."
    exit 2
}
if (-not (Test-Path -LiteralPath $OutlookExe)) { throw "Outlook is not at $OutlookExe." }

$uptime = ((Get-Date) - (Get-CimInstance Win32_OperatingSystem).LastBootUpTime).TotalSeconds
$wait = Get-UptimeWait $uptime $MinUptimeSeconds
if ($wait -gt 0) {
    Write-Host ("waiting {0} s before starting Outlook: the guest has been up {1:N0} s, and an Outlook started within about two minutes of a boot met the Object Model Guard prompt (measured 2026-11-17)" -f $wait, $uptime)
    Start-Sleep -Seconds $wait
}

$jobDir = Join-Path $JobRoot ('unelevated-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Force -Path $jobDir | Out-Null
$starter = Join-Path $jobDir 'start.ps1'
$result = Join-Path $jobDir 'result.txt'
Set-Content -LiteralPath $starter -Value (New-StarterScript -Exe $OutlookExe -ProfileName $Profile -Minutes $MaxMinutes -ResultPath $result) -Encoding UTF8

if (Get-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue) { Unregister-ScheduledTask -TaskName $TaskName -Confirm:$false }
$action = New-ScheduledTaskAction -Execute 'powershell.exe' -Argument "-NoProfile -NonInteractive -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$starter`""
$principal = New-ScheduledTaskPrincipal -UserId "$env:USERDOMAIN\$env:USERNAME" -LogonType Interactive -RunLevel Limited
$settings = New-ScheduledTaskSettingsSet -Hidden -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -ExecutionTimeLimit ([TimeSpan]::FromMinutes($MaxMinutes + 5)) -MultipleInstances IgnoreNew
Register-ScheduledTask -TaskName $TaskName -Action $action -Principal $principal -Settings $settings | Out-Null
Start-ScheduledTask -TaskName $TaskName
Write-Host "task $TaskName (Interactive, RunLevel Limited) started; job $jobDir"

# On the stopwatch, like the starter's own wait: a wall clock moved ahead would end it early.
$waited = [System.Diagnostics.Stopwatch]::StartNew()
while ($waited.Elapsed.TotalMinutes -lt ($MaxMinutes + 2) -and -not (Test-Path -LiteralPath $result)) { Start-Sleep -Seconds 2 }
if (-not (Test-Path -LiteralPath $result)) { Write-Host "FAILED: the starter wrote nothing in $($MaxMinutes + 2) min (job kept at $jobDir)."; exit 1 }
$lines = @(Get-Content -LiteralPath $result)
foreach ($l in $lines) { Write-Host "  $l" }
try { Unregister-ScheduledTask -TaskName $TaskName -Confirm:$false } catch { }

# The one thing this script exists for: an Outlook that is NOT elevated. Read its token.
$outlook = @(Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue)
if ($outlook.Count -eq 0) { Write-Host 'FAILED: OUTLOOK.EXE is not running after the start.'; exit 1 }
$elevation = Get-ProcessElevation -ProcessId $outlook[0].Id
if ($elevation -ne 0) {
    Write-Host "FAILED: OUTLOOK.EXE pid $($outlook[0].Id) reads elevation=$elevation. An elevated Outlook does not feed the index; this start achieved nothing."
    exit 1
}
$wizard = Get-ActivationWizardTally $lines
if ($wizard.Stuck -gt 0) { Write-Host "FAILED: Office's activation wizard ('$ActivationWizardTitle') stayed up - see the ACTIVATION-WIZARD-STUCK line above. Outlook (pid $($outlook[0].Id)) is left running."; exit 1 }
if (-not ($lines -match '^EXPLORER-UP')) { Write-Host "FAILED: Outlook (pid $($outlook[0].Id), not elevated) showed no main window in $MaxMinutes min."; exit 1 }
Write-Host "OK: OUTLOOK.EXE pid $($outlook[0].Id) in session $($outlook[0].SessionId), NOT elevated, profile '$Profile'. Left running - close it with Testbed/host/Restart-Guest.ps1."
# The runner reads this line into its summary: a run that started Outlook says whether Office's nag was in the way.
Write-Host "ACTIVATION-WIZARD-DISMISSALS $($wizard.Dismissed)"
exit 0
