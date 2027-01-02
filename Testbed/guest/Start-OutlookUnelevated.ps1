# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    Starts Outlook on a named profile on a test guest's desktop, not elevated, and returns once its main window is up.

.DESCRIPTION
    Runs on a test guest, in Windows PowerShell 5.1, from the elevated PowerShell Direct session, as the user who is logged
    on. It only starts Outlook: it reads no mail, holds no COM reference, and never quits or kills Outlook.
    Testbed/host/Restart-Guest.ps1 closes it.

    Why not elevated: an elevated Outlook does not use Windows Search. It never adds itself to the crawl scope, gives the
    indexer no items and reports Store.IsInstantSearchEnabled = False. Started not elevated, the same Outlook registers
    within seconds and gives the indexer every item of the stores its profile opens. This script starts Outlook through a
    scheduled task that runs on the desktop at RunLevel Limited, which is how Outlook runs when a person starts it.

    To fill the index (Testbed/README.md section 1, step 8c): set the crawl scope
    (Set-OutlookIndexingDisabled.ps1 -Enable -Execute), run this once for each profile, and let
    Set-OutlookIndexingDisabled.ps1 -Verify -WaitMinutes say when the crawl is done.

    It refuses while Outlook runs, because that one may be elevated, and it refuses a profile that does not exist, because
    Outlook would then ask which profile to open. Afterwards it reads the token of the new OUTLOOK.EXE, and fails when that
    one is elevated after all.

    Office's activation wizard: on a guest past Office's 30-day activation grace (Testbed/MEDIA.md, "The licence clocks")
    every start with a window raises the modal "Microsoft Office Activation Wizard", and Outlook's main window does not
    open until that is closed. This script closes it with its own Close button, or with WM_CLOSE to that one window when
    the button cannot be pressed, and presses nothing else on it. It prints an ACTIVATION-WIZARD-DISMISSED line each time,
    and ACTIVATION-WIZARD-DISMISSALS <n> at the end, which Testbed/host/Invoke-LiveTierOnGuest.ps1 puts in its summary. A
    wizard that does not close fails the start.

    Office's one-time hints are marked as seen before Outlook starts. A guest goes back to its checkpoint after every run,
    so without this Outlook shows its hint "New roaming signatures" beside the first draft of each run, over the add-in's
    pane and its buttons.

    Exit codes: 0 Outlook runs, not elevated, with its main window up; 1 it does not; 2 a refusal. It throws away from a
    test guest.

.PARAMETER Profile
    The Outlook profile to open, by its name under HKCU\Software\Microsoft\Office\16.0\Outlook\Profiles.

.PARAMETER MaxMinutes
    How long to wait for Outlook's main window. On an indexed guest that took 94 to 585 s, and more than 10 minutes while
    the host's processors were fully busy. When the time runs out, the script says what Outlook was doing: its processor
    time, how much of it fell in the last minute, and its visible windows. That tells a slow start from a blocked one.

.PARAMETER MinUptimeSeconds
    Start Outlook only once the guest has been up this long; 0 starts it at once. Runs on the Exchange VM pass 240: there
    an Outlook started soon after a boot puts up the Object Model Guard's prompt.

.PARAMETER ExpectedUser
    The users a test guest may be logged on as. Anybody else is refused.

.PARAMETER ExpectedComputerNamePrefix
    What a test guest's computer name starts with. Any other computer is refused.

.PARAMETER OutlookExe
    The Outlook to start.

.PARAMETER JobRoot
    The folder for the script the task runs and for its result.

.PARAMETER SelfTest
    Checks the script the task runs, the task's run level and the waits. Starts no task and no Outlook, on any machine.

.EXAMPLE
    .\Start-OutlookUnelevated.ps1 -Profile OutlookAI-Tier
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

# The modal window Office puts up once its activation grace has run out (Testbed/MEDIA.md, "The licence clocks"). It
# belongs to OUTLOOK.EXE, has exactly this title, and keeps Outlook's main window from opening until it is closed.
$ActivationWizardTitle = 'Microsoft Office Activation Wizard'

# The hints Outlook puts over a mail's window, by the name Office keeps each under in Common\TeachingCallouts. 2 is what
# Office writes there once a person has closed one.
$TeachingCallouts = @('RoamingSigTeachingCallout', 'MeetDarkModeComposeTeachingCallout')

# What the starter needs to know about windows. It is compiled together with Core's window calls (NativeWindows.cs), which
# it uses.
$script:UnelevatedWinSource = @'
using System; using System.Text; using System.Runtime.InteropServices; using OutlookAI.Core.AddIn;
public static class OaiUnelevatedWin {
    // EnumWindows, GetWindowThreadProcessId, GetClassNameW, IsWindowVisible and IsWindow are Core's
    // (NativeWindows.cs, compiled after this source).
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

# travels-alone: it needs Core's NativeWindows.cs beside it, where Invoke-LiveTierOnGuest.ps1 puts it, wherever a run starts it from.
# So the functions below that ScriptHelpers.ps1 also has are copies; Tools/Checks/check-powershell-51.ps1 holds them identical.
function Get-NativeWindowsSource {
    foreach ($candidate in @((Join-Path $PSScriptRoot 'NativeWindows.cs'), (Join-Path $PSScriptRoot '..\..\McpServer\OutlookAI.Core.AddIn\NativeWindows.cs'))) {
        if (Test-Path -LiteralPath $candidate) { return [System.IO.File]::ReadAllText($candidate) }
    }
    throw "NativeWindows.cs is neither beside $PSScriptRoot nor in this checkout's McpServer\OutlookAI.Core.AddIn: stage it with the guest scripts, as Invoke-LiveTierOnGuest.ps1 does."
}

# The script the task runs, in session 1, not elevated: it starts Outlook on the profile and waits until Outlook's main
# window (class rctrl_renwnd32) is visible. If Office's activation wizard comes up, it closes that and reports it. It
# writes result.txt last.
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

# How long to wait until the guest has been up -MinUptimeSeconds. On the Exchange VM an Outlook started 38 s or 79 s after
# a boot put the Object Model Guard's Allow/Deny prompt in front of the first address read from outside Outlook, although
# Security Center already said that Defender was up to date. One started 2 or 8 minutes after a boot did not.
function Get-UptimeWait([double] $UptimeSeconds, [int] $MinUptimeSeconds) {
    if ($MinUptimeSeconds -le 0 -or $UptimeSeconds -ge $MinUptimeSeconds) { return 0 }
    return [int][Math]::Ceiling($MinUptimeSeconds - $UptimeSeconds)
}

# What the starter's result says about Office's activation wizard: how many times it was closed, and whether one stayed up.
function Get-ActivationWizardTally([string[]] $Lines) {
    $all = @($Lines | Where-Object { $null -ne $_ })
    return [pscustomobject]@{
        Dismissed = @($all | Where-Object { $_ -match '^ACTIVATION-WIZARD-DISMISSED ' }).Count
        Stuck     = @($all | Where-Object { $_ -match '^ACTIVATION-WIZARD-STUCK ' }).Count
    }
}

# Why no main window came: the starter's own error when it stopped with one, which it can do within seconds, and else that
# the time ran out.
function Get-NoWindowReason([string[]] $Lines, [int] $Minutes) {
    $failed = @($Lines | Where-Object { $_ -match '^STARTER FAILED: ' })
    if ($failed.Count -gt 0) { return 'has no main window, because the script that starts it stopped with an error: ' + ($failed[0] -replace '^STARTER FAILED: ', '') }
    return "showed no main window in $Minutes min"
}

# Whether a process's token is elevated. Stands above the self-test, which reads a real token with it.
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

function Invoke-SelfTest {
    # The assertions are in ScriptHelpers.ps1, loaded only here: a run on a guest has this script without that file, and
    # never passes -SelfTest.
    . (Join-Path $PSScriptRoot 'ScriptHelpers.ps1')
    Start-SelfTest
    # Against real tokens: this process's own reads as elevated or not, and process 0, which Windows does not let anybody
    # open, reads as -1.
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
    Assert-SelfTestTrue 'a start that ran out of time says so' ((Get-NoWindowReason @('started OUTLOOK.EXE', 'NO-EXPLORER within 20 min') 20) -eq 'showed no main window in 20 min')
    Assert-SelfTestTrue 'and one whose starter stopped with an error says that error, and no time' ((Get-NoWindowReason @('started OUTLOOK.EXE', 'STARTER FAILED: no such file') 20) -match 'stopped with an error: no such file$')
    Assert-SelfTestTrue 'the starter carries Core''s window calls after its own' ($text.Contains('public static partial class NativeWindows') -and $text.IndexOf('public static class OaiUnelevatedWin') -lt $text.IndexOf('public static partial class NativeWindows'))
    $compiled = $true
    try { if (-not ('OaiUnelevatedWin' -as [type])) { Add-Type -TypeDefinition ($script:UnelevatedWinSource + "`n" + (Get-NativeWindowsSource)) } } catch { $compiled = $false; Write-Host "  compile error: $($_.Exception.Message)" }
    Assert-SelfTestTrue 'and the two compile together in this shell' ($compiled -and [bool]('OaiUnelevatedWin' -as [type]))
    # Read from the parsed file, so that the text of this check does not count as a use.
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

# The guest guard.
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

$uptime = ((Get-Date) - (Get-CimInstance Win32_OperatingSystem -Property LastBootUpTime).LastBootUpTime).TotalSeconds
$wait = Get-UptimeWait $uptime $MinUptimeSeconds
if ($wait -gt 0) {
    Write-Host ("waiting {0} s before starting Outlook: the guest has been up {1:N0} s, and an Outlook started within about two minutes of a boot meets the Object Model Guard prompt" -f $wait, $uptime)
    Start-Sleep -Seconds $wait
}

$calloutKey = 'HKCU:\Software\Microsoft\Office\16.0\Common\TeachingCallouts'
if (-not (Test-Path -LiteralPath $calloutKey)) { New-Item -Path $calloutKey -Force | Out-Null }
foreach ($callout in $TeachingCallouts) { Set-ItemProperty -LiteralPath $calloutKey -Name $callout -Value 2 -Type DWord }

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

# On a stopwatch: on a guest with a frozen clock the wall clock can move ahead during the wait, which would end it early.
$waited = [System.Diagnostics.Stopwatch]::StartNew()
while ($waited.Elapsed.TotalMinutes -lt ($MaxMinutes + 2) -and -not (Test-Path -LiteralPath $result)) { Start-Sleep -Seconds 2 }
if (-not (Test-Path -LiteralPath $result)) { Write-Host "FAILED: the starter wrote nothing in $($MaxMinutes + 2) min (job kept at $jobDir)."; exit 1 }
$lines = @(Get-Content -LiteralPath $result)
foreach ($l in $lines) { Write-Host "  $l" }
try { Unregister-ScheduledTask -TaskName $TaskName -Confirm:$false } catch { }

# Outlook must not be elevated. Read its token.
$outlook = @(Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue)
if ($outlook.Count -eq 0) { Write-Host 'FAILED: OUTLOOK.EXE is not running after the start.'; exit 1 }
$elevation = Get-ProcessElevation -ProcessId $outlook[0].Id
if ($elevation -ne 0) {
    Write-Host "FAILED: OUTLOOK.EXE pid $($outlook[0].Id) reads elevation=$elevation. An elevated Outlook does not feed the index; this start achieved nothing."
    exit 1
}
$wizard = Get-ActivationWizardTally $lines
if ($wizard.Stuck -gt 0) { Write-Host "FAILED: Office's activation wizard ('$ActivationWizardTitle') stayed up - see the ACTIVATION-WIZARD-STUCK line above. Outlook (pid $($outlook[0].Id)) is left running."; exit 1 }
if (-not ($lines -match '^EXPLORER-UP')) { Write-Host "FAILED: Outlook (pid $($outlook[0].Id), not elevated) $(Get-NoWindowReason $lines $MaxMinutes)."; exit 1 }
Write-Host "OK: OUTLOOK.EXE pid $($outlook[0].Id) in session $($outlook[0].SessionId), NOT elevated, profile '$Profile'. Left running - close it with Testbed/host/Restart-Guest.ps1."
# Testbed/host/Invoke-LiveTierOnGuest.ps1 reads this line into its summary.
Write-Host "ACTIVATION-WIZARD-DISMISSALS $($wizard.Dismissed)"
exit 0
