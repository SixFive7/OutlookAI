# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    The guest's half of a sign-in on the Exchange VM: finds the page of Outlook's account setup or of the
    Microsoft 365 sign-in, puts the keyboard focus in the right field and says so, so that the host can type
    the password or the code. It never receives, holds, reads or writes either.

.DESCRIPTION
    Testbed/host/Invoke-ExchangeSignIn.ps1 runs it step by step, in the guest's interactive session, through
    Register-InteractiveTask.ps1 -RunLevel Limited, the level Outlook runs at there. It is not meant to be run
    by hand, though -Step Inspect is safe.

    The host types the secrets through Hyper-V's synthetic keyboard (Msvm_Keyboard.TypeText), so nothing in the
    guest but the sign-in page itself ever holds them: not this script, no scheduled task, no file, no pipe.
    Those keystrokes go to whatever has the focus, so the work here is to make the focus certain:

      1. find the page's window and the one field the next keystrokes are for;
      2. bring that window to the front and focus the field;
      3. read the focus back (the field, in that window, and for a password a field that reports IsPassword),
         and only then write READY;
      4. watch the focus until the host says that it has typed (the .go file), and write LOST-FOCUS the moment
         it moves. The host types only on READY and stops on anything else.

    Steps (-Step):
      Inspect        Reads only: every top-level window, and the UI Automation tree of each one that is no
                     Outlook mail window. Writes <StatusDir>\inspect.txt.
      OpenAddAccount For a second account: gives the running Outlook its own "Add Account..." command and waits
                     for the "Email Account Setup" dialog. The command blocks its caller until the dialog
                     closes, so a hidden helper process gives it. DONE when the dialog is up (ALREADY-OPEN in
                     the detail when it was up before).
      Address        The address box of that dialog, or with -Browser of the web page: emptied when it holds
                     anything, then focused.
      Password       The sign-in page's password field, focused.
      Code           The verification page's code field, focused.
      Page           Reads only: which sign-in page shows, with its visible texts. PASSWORD, CODE, MFA
                     (Microsoft asks for a second factor, or to register one), DEVICE (the offer to sign in to
                     all apps), ERROR, OTHER or NONE. With no sign-in window up it reads Outlook's own setup
                     dialog: SETUP-ADDED, SETUP-FAILED, SETUP-BUSY, SETUP-START (the address page) or
                     SETUP-OTHER.
      Choose         Presses one named control (-ControlName) on the sign-in page, in Outlook's setup dialog or
                     in a question Outlook asks. It sends no key. A check box it only clears.
      Verify         Reads only, over COM: an Exchange account whose address is -Account, with its store in
                     cached mode and connected (500, 600 or 700). SIGNED-IN or NOT-SIGNED-IN, with what was
                     seen. With -Browser: the InPrivate window shows Outlook on the web.
      OpenBrowser    With -Browser: opens Outlook on the web in an InPrivate Edge window.
      SignOutBrowser With -Browser: signs out there, says whether the page confirmed it, and closes every
                     InPrivate Edge window.

    Each step writes <StatusDir>\<Step>.status.txt: a STATE line (READY, DONE, SIGNED-IN, NOT-SIGNED-IN,
    NOT-FOUND, LOST-FOCUS, TIMEOUT, REFUSED, UNEXPECTED or STUCK) and below it what was seen. It never writes a
    field's value. On a sign-in page a control's name can be the account's address.

    The tree of Outlook's mail windows (class rctrl_renwnd32) is never read, because they show real mail.

.PARAMETER Step
    The step to run.

.PARAMETER Browser
    Outlook on the web in an InPrivate Edge window, in place of Outlook's own sign-in.

.PARAMETER ControlName
    With -Step Choose: the name of the control to press, matched whole and without regard to case.

.PARAMETER Account
    With -Step Verify: the address of the account.

.PARAMETER WaitSeconds
    How long to wait for the page to appear.

.PARAMETER HoldSeconds
    After READY: how long to watch the focus for the host's .go file.

.PARAMETER StatusDir
    Where the status files go. The host reads them over PowerShell Direct.

.PARAMETER ExpectedUser
    The only users this runs for.
#>
[CmdletBinding()]
param(
    [ValidateSet('Inspect', 'OpenAddAccount', 'Address', 'Password', 'Code', 'Page', 'Choose', 'Verify', 'OpenBrowser', 'SignOutBrowser')] [string] $Step = 'Inspect',
    [switch] $Browser,
    [string] $ControlName,
    [string] $Account,
    [int] $WaitSeconds = 90,
    [int] $HoldSeconds = 60,
    [string] $StatusDir = 'C:\OutlookAI-Q5\exchange\signin',
    [string[]] $ExpectedUser = @('vmadmin')
)

$ErrorActionPreference = 'Stop'

# First the guard: this drives a mail account's setup, so it runs on a test guest only.
. "$PSScriptRoot\OutlookMapiInterop.ps1"
Assert-TestbedGuest -ExpectedUser $ExpectedUser
. (Join-Path $PSScriptRoot 'ScriptHelpers.ps1')

Add-Type -AssemblyName UIAutomationClient
Add-Type -AssemblyName UIAutomationTypes
if (-not ('OutlookAI.SignInWindow' -as [type])) {
    # MSAA (oleacc.dll and the Framework's Accessibility assembly, both part of Windows) for Outlook's own
    # dialogs: UI Automation shows their NetUIHWND pane and none of the controls in it, such as the "Done"
    # button, and IAccessible does.
    Add-Type -ReferencedAssemblies 'Accessibility' -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using Accessibility;
namespace OutlookAI {
    public static class SignInWindow {
        [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr hWnd);
        [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
        [DllImport("user32.dll")] public static extern bool IsIconic(IntPtr hWnd);
        [DllImport("user32.dll")] public static extern IntPtr GetAncestor(IntPtr hWnd, uint flags);
        [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);
        [DllImport("user32.dll")] public static extern bool AttachThreadInput(uint idAttach, uint idAttachTo, bool fAttach);
        [DllImport("user32.dll")] public static extern bool BringWindowToTop(IntPtr hWnd);
        [DllImport("user32.dll")] public static extern bool PostMessage(IntPtr hWnd, uint msg, IntPtr wParam, IntPtr lParam);
        [DllImport("user32.dll")] public static extern void keybd_event(byte vk, byte scan, uint flags, UIntPtr extra);
        [DllImport("kernel32.dll")] public static extern uint GetCurrentThreadId();

        // Takes the foreground for hWnd from whichever thread holds it now, by attaching this thread's
        // input to that one for the moment of the call - the documented condition SetForegroundWindow
        // otherwise refuses a background process.
        public static bool TakeForeground(IntPtr hWnd) {
            IntPtr current = GetForegroundWindow();
            if (current == hWnd) { return true; }
            uint ignored;
            uint holder = GetWindowThreadProcessId(current, out ignored);
            uint self = GetCurrentThreadId();
            bool attached = holder != 0 && holder != self && AttachThreadInput(self, holder, true);
            try { BringWindowToTop(hWnd); return SetForegroundWindow(hWnd); }
            finally { if (attached) { AttachThreadInput(self, holder, false); } }
        }

        public static uint ForegroundProcessId() {
            uint pid;
            GetWindowThreadProcessId(GetForegroundWindow(), out pid);
            return pid;
        }

        public static void PressEscape() {
            keybd_event(0x1B, 0, 0, UIntPtr.Zero);
            keybd_event(0x1B, 0, 2, UIntPtr.Zero);
        }
        [DllImport("oleacc.dll")] private static extern int AccessibleObjectFromWindow(IntPtr hwnd, uint id, ref Guid iid, [MarshalAs(UnmanagedType.IUnknown)] out object accessible);
        [DllImport("oleacc.dll")] private static extern int AccessibleChildren(IAccessible container, int start, int count, [Out] object[] children, out int obtained);

        public sealed class Node {
            public IAccessible Owner; public int ChildId; public string Name; public int Role; public int State; public int Depth;
        }

        public static List<Node> Walk(IntPtr hwnd, int maxNodes) {
            var nodes = new List<Node>();
            Guid iid = new Guid("618736E0-3C3D-11CF-810C-00AA00389B71");
            object root;
            if (AccessibleObjectFromWindow(hwnd, 0xFFFFFFFC, ref iid, out root) != 0 || root == null) { return nodes; }
            Visit((IAccessible)root, 0, nodes, maxNodes);
            return nodes;
        }

        private static void Visit(IAccessible acc, int depth, List<Node> nodes, int maxNodes) {
            if (depth > 30 || nodes.Count >= maxNodes) { return; }
            int count = 0;
            try { count = acc.accChildCount; } catch { return; }
            if (count <= 0) { return; }
            object[] children = new object[count];
            int got;
            if (AccessibleChildren(acc, 0, count, children, out got) != 0) { return; }
            for (int i = 0; i < got && nodes.Count < maxNodes; i++) {
                IAccessible child = children[i] as IAccessible;
                if (child != null) {
                    nodes.Add(Describe(child, 0, depth));
                    Visit(child, depth + 1, nodes, maxNodes);
                } else if (children[i] is int) {
                    nodes.Add(Describe(acc, (int)children[i], depth));
                }
            }
        }

        private static Node Describe(IAccessible acc, int childId, int depth) {
            var n = new Node { Owner = acc, ChildId = childId, Depth = depth, Name = "", Role = 0, State = 0 };
            try { n.Name = acc.get_accName(childId) ?? ""; } catch { }
            try { object r = acc.get_accRole(childId); if (r is int) { n.Role = (int)r; } } catch { }
            try { object s = acc.get_accState(childId); if (s is int) { n.State = (int)s; } } catch { }
            return n;
        }

        public static int StateOf(Node n) {
            try { object s = n.Owner.get_accState(n.ChildId); if (s is int) { return (int)s; } } catch { }
            return -1;
        }

        public static void DoDefault(Node n) { n.Owner.accDoDefaultAction(n.ChildId); }
    }
}
'@
}

# MSAA roles and states this script reads (oleacc.h).
$MsaaRolePushButton = 0x2B
$MsaaRoleCheckButton = 0x2C
$MsaaStateUnavailable = 0x1
$MsaaStateChecked = 0x10
$MsaaStateInvisible = 0x8000

# The MSAA nodes of one top-level Outlook dialog: its own window's, and those of every NetUIHWND below it.
function Get-MsaaNodes($Window) {
    $handles = @([IntPtr]$Window.Handle)
    foreach ($e in (Get-Descendants $Window.Element 500)) {
        try { if ($e.Current.ClassName -eq 'NetUIHWND' -and $e.Current.NativeWindowHandle -ne 0) { $handles += [IntPtr]$e.Current.NativeWindowHandle } } catch { }
    }
    $nodes = @()
    foreach ($h in $handles) { $nodes += [OutlookAI.SignInWindow]::Walk($h, 800) }
    return $nodes
}

$A = [System.Windows.Automation.AutomationElement]
$Raw = [System.Windows.Automation.TreeWalker]::RawViewWalker
if (-not (Test-Path -LiteralPath $StatusDir)) { New-Item -ItemType Directory -Force -Path $StatusDir | Out-Null }
$statusPath = Join-Path $StatusDir ($Step + '.status.txt')
$goPath = Join-Path $StatusDir ($Step + '.go')
Remove-Item -LiteralPath $statusPath, $goPath -Force -ErrorAction SilentlyContinue

function Short([string] $s) {
    if ($null -eq $s) { return '' }
    $t = $s -replace '[\r\n]+', ' '
    if ($t.Length -gt 90) { return $t.Substring(0, 90) + '...' }
    return $t
}

function Write-Status([string] $State, [string[]] $Detail) {
    $lines = @(('STATE ' + $State), ('AT ' + (Get-Date).ToString('o')))
    if ($Detail) { $lines += $Detail }
    [IO.File]::WriteAllLines($statusPath, $lines)
    Write-Host ($lines -join [Environment]::NewLine)
}

function Get-ProcessName([int] $ProcessId) {
    try { return (Get-Process -Id $ProcessId -ErrorAction Stop).ProcessName } catch { return '?' }
}

# Top-level windows, with their process names. Outlook's mail windows are marked, so that nothing below reads
# their tree.
function Get-TopWindows {
    $list = @()
    $w = $Raw.GetFirstChild($A::RootElement)
    while ($null -ne $w) {
        try {
            $c = $w.Current
            $list += [pscustomobject]@{
                Element = $w; Name = $c.Name; Class = $c.ClassName; ProcessId = $c.ProcessId
                Process = (Get-ProcessName $c.ProcessId); Handle = $c.NativeWindowHandle; Offscreen = $c.IsOffscreen
                MailWindow = ($c.ClassName -eq 'rctrl_renwnd32')
            }
        }
        catch { }
        $w = $Raw.GetNextSibling($w)
    }
    return $list
}

# A window's line in Inspect's record. The title of a mail window is a mail's subject, or a folder and the mailbox's address,
# so that stays out of the file.
function Format-TopWindow($Window) {
    $name = Short $Window.Name
    $note = ''
    if ($Window.MailWindow) { $name = '(a mail window)'; $note = ' (Outlook window - not walked)' }
    return ('TOP "{0}" class={1} process={2} handle={3} offscreen={4}{5}' -f $name, $Window.Class, $Window.Process, $Window.Handle, $Window.Offscreen, $note)
}

# Whether one of these texts is Microsoft's word that the session has ended. Its page says it in more than one way.
function Test-SaysSignedOut([string[]] $Texts) {
    return (@($Texts | Where-Object { $_ -match "(?i)\byou('ve|'re| have| are)? signed out\b|\bsigned out of your account\b|\bclose all browser windows\b" }).Count -gt 0)
}

# Every element under one window, in the raw view: NetUI and web content put controls under panes that the
# control view leaves out.
function Get-Descendants($Element, [int] $Max = 3000) {
    $found = New-Object System.Collections.Generic.List[object]
    $stack = New-Object System.Collections.Generic.Stack[object]
    $stack.Push($Element)
    while ($stack.Count -gt 0 -and $found.Count -lt $Max) {
        $e = $stack.Pop()
        $child = $Raw.GetFirstChild($e)
        while ($null -ne $child) {
            $found.Add($child)
            $stack.Push($child)
            $child = $Raw.GetNextSibling($child)
        }
    }
    return $found
}

function Describe-Focus {
    $f = $null
    try { $f = $A::FocusedElement } catch { }
    if ($null -eq $f) { return [pscustomobject]@{ Element = $null; Text = 'FOCUS (none)'; TopHandle = 0; IsPassword = $false } }
    $c = $f.Current
    $top = [OutlookAI.SignInWindow]::GetAncestor([IntPtr]$c.NativeWindowHandle, 2)
    if ($c.NativeWindowHandle -eq 0) {
        $p = $f
        while ($true) {
            $parent = $Raw.GetParent($p)
            if ($null -eq $parent -or [System.Windows.Automation.Automation]::Compare($parent, $A::RootElement)) { break }
            $p = $parent
        }
        $top = [IntPtr]$p.Current.NativeWindowHandle
    }
    $fg = [OutlookAI.SignInWindow]::GetForegroundWindow()
    $text = ('FOCUS {0} aid="{1}" class="{2}" password={3} process={4} topHandle={5} foreground={6}' -f
        $c.ControlType.ProgrammaticName.Replace('ControlType.', ''), $c.AutomationId, $c.ClassName, $c.IsPassword,
        (Get-ProcessName $c.ProcessId), $top, $fg)
    return [pscustomobject]@{ Element = $f; Text = $text; TopHandle = [int64]$top; Foreground = [int64]$fg; IsPassword = [bool]$c.IsPassword; Aid = $c.AutomationId; Class = $c.ClassName }
}

function Bring-ToFront($Window) {
    $h = [IntPtr]$Window.Handle
    # On a fresh guest the Start menu is open, its search box holds the focus, and SetForegroundWindow alone
    # leaves it there. Escape only when the shell's own Start or search holds the foreground: in a dialog it
    # would cancel.
    $holder = Get-ProcessName ([int][OutlookAI.SignInWindow]::ForegroundProcessId())
    if (@('SearchHost', 'StartMenuExperienceHost', 'ShellExperienceHost') -contains $holder) {
        [OutlookAI.SignInWindow]::PressEscape()
        Start-Sleep -Milliseconds 700
    }
    if ([OutlookAI.SignInWindow]::IsIconic($h)) { [void][OutlookAI.SignInWindow]::ShowWindow($h, 9) }
    [void][OutlookAI.SignInWindow]::TakeForeground($h)
    Start-Sleep -Milliseconds 400
}

# The windows each page can be in. Windows' web account manager shows the sign-in page, in a window of the
# AAD broker plugin or of the application frame host, and which one differs between builds of Windows.
function Find-PageWindow([string] $Page) {
    $tops = @(Get-TopWindows | Where-Object { -not $_.MailWindow -and -not $_.Offscreen })
    # The InPrivate Edge window that -Step OpenBrowser opened.
    if ($Browser) { return @($tops | Where-Object { $_.Process -eq 'msedge' -and $_.Class -eq 'Chrome_WidgetWin_1' -and $_.Name -match 'InPrivate' }) }
    switch ($Page) {
        'Address' { return @($tops | Where-Object { $_.Process -eq 'OUTLOOK' -and $_.Class -eq 'NUIDialog' }) }
        default {
            # UI Automation reports the frame of the sign-in page ("Workplace or school account", a WebView
            # inside it) under explorer's process id, so its class identifies it. Outlook's own setup dialogs
            # are NUIDialog windows of OUTLOOK.
            return @($tops | Where-Object {
                    $_.Class -eq 'ApplicationFrameWindow' -or
                    $_.Process -match '^(Microsoft\.AAD\.BrokerPlugin|ApplicationFrameHost)$' -or
                    ($_.Process -eq 'OUTLOOK' -and $_.Class -eq 'NUIDialog')
                })
        }
    }
}

function Find-Field($Window, [string] $Page) {
    $all = Get-Descendants $Window.Element
    foreach ($e in $all) {
        try { $c = $e.Current } catch { continue }
        switch ($Page) {
            # In the dialog of Outlook's first start the box is a RICHEDIT60W. Opened by "Add Account..." it is
            # a NetUITextbox named "Email address", and the rich edit shows under it only once it has the focus.
            'Address' {
                # The address box of Microsoft's sign-in page has the id i0116.
                if ($Browser) {
                    if ($c.ControlType -eq [System.Windows.Automation.ControlType]::Edit -and -not $c.IsPassword -and $c.IsEnabled -and
                        ($c.AutomationId -eq 'i0116' -or $c.Name -match '(?i)email|phone|skype')) { return $e }
                    continue
                }
                if ($c.ClassName -eq 'RICHEDIT60W') { return $e }
                if ($c.ClassName -eq 'NetUITextbox' -and $c.ControlType -eq [System.Windows.Automation.ControlType]::Edit -and
                    [string]::Equals($c.Name, 'Email address', [StringComparison]::OrdinalIgnoreCase) -and -not $c.IsPassword) { return $e }
            }
            'Password' { if ($c.IsPassword -and $c.IsEnabled) { return $e } }
            'Code' {
                if (-not $c.IsPassword -and $c.IsEnabled -and $c.ControlType -eq [System.Windows.Automation.ControlType]::Edit -and
                    ($c.AutomationId -match 'OTC|otc|code' -or $c.Name -match '(?i)code')) { return $e }
            }
        }
    }
    return $null
}

if ($Step -eq 'Inspect') {
    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add('INSPECT at ' + (Get-Date).ToString('o') + ' session ' + [Diagnostics.Process]::GetCurrentProcess().SessionId)
    $tops = Get-TopWindows
    foreach ($t in $tops) {
        $lines.Add((Format-TopWindow $t))
    }
    foreach ($t in @($tops | Where-Object { -not $_.MailWindow -and -not $_.Offscreen -and $_.Class -notmatch '^(Shell_TrayWnd|Shell_SecondaryTrayWnd|Progman|ConsoleWindowClass)$' })) {
        $lines.Add('')
        $lines.Add('=== ' + (Short $t.Name) + ' / ' + $t.Class + ' / ' + $t.Process)
        foreach ($e in (Get-Descendants $t.Element 1500)) {
            try {
                $c = $e.Current
                if ($c.IsOffscreen -and -not $c.HasKeyboardFocus) { continue }
                $pats = @($e.GetSupportedPatterns() | ForEach-Object { $_.ProgrammaticName -replace 'PatternIdentifiers.Pattern', '' })
                $lines.Add(('  {0} name="{1}" aid="{2}" class="{3}" enabled={4}{5}{6} [{7}]' -f $c.ControlType.ProgrammaticName.Replace('ControlType.', ''), (Short $c.Name), $c.AutomationId, $c.ClassName, $c.IsEnabled, $(if ($c.IsPassword) { ' PASSWORD' } else { '' }), $(if ($c.HasKeyboardFocus) { ' FOCUSED' } else { '' }), ($pats -join ',')))
            }
            catch { }
        }
        if ($t.Class -eq 'NUIDialog') {
            foreach ($n in (Get-MsaaNodes $t)) {
                if (-not $n.Name -and $n.Role -ne $MsaaRolePushButton -and $n.Role -ne $MsaaRoleCheckButton) { continue }
                $lines.Add(('  MSAA{0} role=0x{1:X2} state=0x{2:X} name="{3}"' -f ('  ' * $n.Depth), $n.Role, $n.State, (Short $n.Name)))
            }
        }
    }
    $lines.Add('')
    $lines.Add((Describe-Focus).Text)
    $out = Join-Path $StatusDir 'inspect.txt'
    [IO.File]::WriteAllLines($out, $lines)
    Write-Status 'DONE' @("inspect: $($lines.Count) line(s) -> $out")
    exit 0
}

if ($Step -eq 'OpenAddAccount') {
    $open = @(Find-PageWindow 'Address' | Where-Object { [string]::Equals($_.Name, 'Email Account Setup', [StringComparison]::OrdinalIgnoreCase) })
    if ($open.Count -gt 0) {
        Write-Status 'DONE' @(('ALREADY-OPEN window "{0}" ({1}) handle={2}' -f (Short $open[0].Name), $open[0].Process, $open[0].Handle))
        exit 0
    }
    # Through the Running Object Table and then the class factory, and starting no Outlook. Office enters the
    # table only once its window has lost the focus, so the table alone misses an Outlook just started.
    $attach = Connect-RunningOutlook
    $app = $attach.App
    if ($null -eq $app) { Write-Status 'NOT-FOUND' @("no running Outlook to ask for Add Account (start it NOT elevated first): $($attach.Why)"); exit 3 }
    $label = ''
    try {
        $explorer = $app.ActiveExplorer()
        if ($null -eq $explorer) { Write-Status 'NOT-FOUND' @('Outlook has no explorer window to carry the command'); exit 3 }
        $label = [string]$explorer.CommandBars.GetLabelMso('AddAccount')
        if (-not $explorer.CommandBars.GetEnabledMso('AddAccount')) { Write-Status 'REFUSED' @("Outlook's AddAccount command ('$label') is disabled"); exit 4 }
    }
    catch { Write-Status 'NOT-FOUND' @("Outlook does not offer the AddAccount command: $($_.Exception.Message)"); exit 3 }
    finally { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app) }

    # The modal command, from a hidden process of its own, which is handed the shared way to attach as text. It
    # exits 3 when it finds no Outlook to give the command to. Otherwise it ends when the dialog closes, or at
    # once when the command fails.
    $helper = (Get-RunningOutlookAttachText) + @'
$attach = Connect-RunningOutlook
if ($null -eq $attach.App) { exit 3 }
try { $attach.App.ActiveExplorer().CommandBars.ExecuteMso('AddAccount') } finally { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($attach.App) }
'@
    $encoded = [Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes($helper))
    $process = Start-Process -FilePath powershell.exe -ArgumentList '-NoProfile', '-NonInteractive', '-WindowStyle', 'Hidden', '-EncodedCommand', $encoded -WindowStyle Hidden -PassThru
    # Opened now, the handle keeps the exit code readable once the process has ended.
    $null = $process.Handle
    $waited = [System.Diagnostics.Stopwatch]::StartNew()
    while ($waited.Elapsed.TotalSeconds -lt $WaitSeconds) {
        $open = @(Find-PageWindow 'Address' | Where-Object { [string]::Equals($_.Name, 'Email Account Setup', [StringComparison]::OrdinalIgnoreCase) })
        if ($open.Count -gt 0) {
            Write-Status 'DONE' @(("OPENED '{0}' through ExecuteMso('AddAccount'), Outlook attached through {5}, helper pid {1}: window ""{2}"" ({3}) handle={4}" -f $label, $process.Id, (Short $open[0].Name), $open[0].Process, $open[0].Handle, $attach.Via))
            exit 0
        }
        if ($process.HasExited -and $process.ExitCode -ne 0) {
            $why = if ($process.ExitCode -eq 3) { 'it found no running Outlook to give the command to' } else { 'the command failed' }
            Write-Status 'NOT-FOUND' @("the helper process (pid $($process.Id)) ended with exit code $($process.ExitCode) before any 'Email Account Setup' window appeared: $why")
            exit 3
        }
        Start-Sleep -Seconds 1
    }
    Write-Status 'NOT-FOUND' @("ExecuteMso('AddAccount') was issued (helper pid $($process.Id)), but no 'Email Account Setup' window appeared within $WaitSeconds s", (Describe-Focus).Text)
    exit 3
}

# ---- Which sign-in page shows: names of the page's controls, never a field's value ----
$MfaPattern = '(?i)(more information required|keep your account secure|verify your identity|approve sign.?in|enter code|security info|authenticator|two-step|multi-factor|additional security verification|action required|help us protect your account|text you a code|call you|use a verification code)'
$ErrorPattern = '(?i)(account or password is incorrect|incorrect password|account (is|has been) locked|doesn''t exist|we couldn''t find an account|something went wrong|sign-in was blocked|your sign-in was successful but)'
$DevicePattern = '(?i)(sign in to all (apps|your apps)|stay signed in to all your apps|no, (sign in to )?this app only|allow my organi[sz]ation to manage my device)'
if ($Step -eq 'Page') {
    $waited = [System.Diagnostics.Stopwatch]::StartNew()
    $kind = 'NONE'
    $texts = @()
    $where = ''
    while ($true) {
        $kind = 'NONE'
        $texts = @()
        $where = ''
        foreach ($w in @(Find-PageWindow 'Any' | Where-Object { $_.Class -ne 'NUIDialog' })) {
            $where = ('window "{0}" class={1} ({2})' -f (Short $w.Name), $w.Class, $w.Process)
            $hasPassword = $false
            $hasCode = $false
            foreach ($e in (Get-Descendants $w.Element 1500)) {
                try { $c = $e.Current } catch { continue }
                if ($c.IsOffscreen) { continue }
                if ($c.IsPassword -and $c.IsEnabled) { $hasPassword = $true }
                if (-not $c.IsPassword -and $c.IsEnabled -and $c.ControlType -eq [System.Windows.Automation.ControlType]::Edit -and
                    ($c.AutomationId -match 'OTC|otc|code' -or $c.Name -match '(?i)code')) { $hasCode = $true }
                $name = Short $c.Name
                if ($name -and @('Text', 'Hyperlink', 'Button', 'Edit') -contains $c.ControlType.ProgrammaticName.Replace('ControlType.', '') -and $texts -notcontains $name) { $texts += $name }
            }
            # A code field first: the authenticator's page also says "Enter code", and the host can answer that
            # page. Every other page of a second factor is MFA.
            $joined = $texts -join ' | '
            if ($hasCode) { $kind = 'CODE' }
            elseif ($joined -match $MfaPattern) { $kind = 'MFA' }
            elseif ($hasPassword) { $kind = 'PASSWORD' }
            elseif ($joined -match $ErrorPattern) { $kind = 'ERROR' }
            elseif ($joined -match $DevicePattern) { $kind = 'DEVICE' }
            else { $kind = 'OTHER' }
            break
        }
        # No sign-in window: Outlook's own setup dialog, its visible MSAA nodes only. A NetUI dialog holds every
        # page it can show, the hidden ones marked STATE_SYSTEM_INVISIBLE.
        if ($kind -eq 'NONE') {
            foreach ($w in @(Find-PageWindow 'Address' | Where-Object { [string]::Equals($_.Name, 'Email Account Setup', [StringComparison]::OrdinalIgnoreCase) })) {
                $where = ('window "{0}" class={1} ({2})' -f (Short $w.Name), $w.Class, $w.Process)
                foreach ($n in (Get-MsaaNodes $w)) {
                    if (($n.State -band $MsaaStateInvisible) -ne 0) { continue }
                    $name = Short $n.Name
                    if ($name -and $texts -notcontains $name) { $texts += $name }
                }
                $joined = $texts -join ' | '
                if ($joined -match '(?i)account successfully (added|updated)') { $kind = 'SETUP-ADDED' }
                elseif ($joined -match '(?i)(something went wrong|couldn''t add your account|couldn''t save your account)') { $kind = 'SETUP-FAILED' }
                elseif ($joined -match '(?i)(searching for accounts|getting things ready|connecting|signing in)') { $kind = 'SETUP-BUSY' }
                elseif ($joined -match '(?i)\bConnect\b' -and $joined -match '(?i)email address') { $kind = 'SETUP-START' }
                else { $kind = 'SETUP-OTHER' }
                break
            }
        }
        if (@('NONE', 'OTHER', 'SETUP-BUSY', 'SETUP-OTHER') -notcontains $kind) { break }
        if ($waited.Elapsed.TotalSeconds -ge [Math]::Max(1, $WaitSeconds)) { break }
        Start-Sleep -Seconds 2
    }
    $detail = @(('PAGE ' + $kind), $where) + @($texts | Select-Object -First 40 | ForEach-Object { 'TEXT ' + $_ })
    Write-Status 'DONE' $detail
    exit 0
}

# ---- Outlook on the web, in an InPrivate Edge window, so that no sign-in outlives the window ----
$OwaUrl = 'https://outlook.office.com/mail/'
$OwaSignOutUrl = 'https://outlook.office.com/owa/logoff.owa'
$EdgeExe = 'C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe'
if ($Step -eq 'OpenBrowser') {
    if (-not $Browser) { Write-Status 'REFUSED' @('-Step OpenBrowser goes with -Browser'); exit 4 }
    if (@(Find-PageWindow 'Any').Count -gt 0) { Write-Status 'REFUSED' @('an InPrivate Edge window is open already - close it first (-Step SignOutBrowser)'); exit 4 }
    if (-not (Test-Path -LiteralPath $EdgeExe)) { Write-Status 'NOT-FOUND' @("Edge is not at $EdgeExe"); exit 3 }
    Start-Process -FilePath $EdgeExe -ArgumentList '--inprivate', '--no-first-run', '--no-default-browser-check', '--new-window', $OwaUrl | Out-Null
    $waited = [System.Diagnostics.Stopwatch]::StartNew()
    while ($waited.Elapsed.TotalSeconds -lt $WaitSeconds) {
        $w = @(Find-PageWindow 'Any') | Select-Object -First 1
        if ($w) { Write-Status 'DONE' @(('OPENED "{0}" ({1}) handle={2}' -f (Short $w.Name), $w.Class, $w.Handle)); exit 0 }
        Start-Sleep -Seconds 1
    }
    Write-Status 'NOT-FOUND' @("no InPrivate Edge window within $WaitSeconds s")
    exit 3
}
if ($Step -eq 'SignOutBrowser') {
    if (-not $Browser) { Write-Status 'REFUSED' @('-Step SignOutBrowser goes with -Browser'); exit 4 }
    $open = @(Find-PageWindow 'Any')
    $detail = @()
    if ($open.Count -gt 0) {
        # Outlook on the web's own sign-out, in the same InPrivate session, and then every InPrivate window
        # closed: that session's cookies end with its last window. The session at Microsoft ends only when its page
        # has loaded, so the record says whether that page was seen.
        Start-Process -FilePath $EdgeExe -ArgumentList '--inprivate', $OwaSignOutUrl | Out-Null
        $waited = [System.Diagnostics.Stopwatch]::StartNew()
        $out = $false
        while (-not $out -and $waited.Elapsed.TotalSeconds -lt $WaitSeconds) {
            Start-Sleep -Seconds 2
            foreach ($w in @(Find-PageWindow 'Any')) {
                if (Test-SaysSignedOut @($w.Name; Get-Descendants $w.Element | ForEach-Object { try { $_.Current.Name } catch { } })) { $out = $true }
            }
        }
        if ($out) { $detail += "signed out through ${OwaSignOutUrl}: the page says so" }
        else { $detail += "NOT SEEN: no page said within $WaitSeconds s that the session is signed out, after $OwaSignOutUrl was opened" }
        foreach ($w in @(Find-PageWindow 'Any')) { $detail += ('closing "{0}"' -f (Short $w.Name)); [void][OutlookAI.SignInWindow]::PostMessage([IntPtr]$w.Handle, 0x0010, [IntPtr]::Zero, [IntPtr]::Zero) }
        Start-Sleep -Seconds 5
    }
    $left = @(Find-PageWindow 'Any').Count
    if ($left -gt 0) { Write-Status 'STUCK' (@($detail) + "$left InPrivate window(s) still open"); exit 1 }
    Write-Status 'DONE' (@($detail) + 'no InPrivate Edge window open')
    exit 0
}

if ($Step -eq 'Verify' -and $Browser) {
    # Loaded once the InPrivate window's title is Outlook's mail page and not a sign-in page.
    $waited = [System.Diagnostics.Stopwatch]::StartNew()
    $seen = 'no InPrivate Edge window'
    while ($waited.Elapsed.TotalSeconds -lt $WaitSeconds) {
        foreach ($w in @(Find-PageWindow 'Any')) {
            $seen = 'InPrivate window "' + (Short $w.Name) + '"'
            if ($w.Name -match '(?i)outlook' -and $w.Name -notmatch '(?i)sign in') { Write-Status 'SIGNED-IN' @($seen); exit 0 }
        }
        Start-Sleep -Seconds 3
    }
    Write-Status 'NOT-SIGNED-IN' @($seen)
    exit 1
}

if ($Step -eq 'Verify') {
    if (-not $Account) { Write-Status 'REFUSED' @('-Step Verify needs -Account'); exit 4 }
    $waited = [System.Diagnostics.Stopwatch]::StartNew()
    $seen = 'no Outlook to attach to'
    while ($waited.Elapsed.TotalSeconds -lt $WaitSeconds) {
        # As in OpenAddAccount: an Outlook that was just started is not in the Running Object Table yet.
        $attach = Connect-RunningOutlook
        $app = $attach.App
        if ($null -eq $app -and $attach.Running) { $seen = "no Outlook to attach to: $($attach.Why)" }
        if ($null -ne $app) {
            try {
                $ns = $app.Session
                $seen = "attached; $($ns.Accounts.Count) account(s), none is an Exchange account for $Account"
                foreach ($a in $ns.Accounts) {
                    if (-not [string]::Equals([string]$a.SmtpAddress, $Account, [StringComparison]::OrdinalIgnoreCase)) { continue }
                    $mode = [int]$a.ExchangeConnectionMode
                    $store = $a.DeliveryStore
                    $cached = $false
                    $storeName = ''
                    if ($null -ne $store) { $cached = [bool]$store.IsCachedExchange; $storeName = [string]$store.DisplayName }
                    $seen = ('account {0}: type {1}, ExchangeConnectionMode {2}, delivery store "{3}" cached={4}, profile "{5}", attached through the {6}' -f $Account, [int]$a.AccountType, $mode, $storeName, $cached, $ns.CurrentProfileName, $(if ($attach.Via -eq 'ClassFactory') { 'class factory' } else { 'Running Object Table' }))
                    if ([int]$a.AccountType -eq 0 -and $cached -and @(500, 600, 700) -contains $mode) {
                        Write-Status 'SIGNED-IN' @($seen)
                        exit 0
                    }
                }
            }
            catch { $seen = "attached, but the read failed: $($_.Exception.Message)" }
            finally { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app) }
        }
        Start-Sleep -Seconds 5
    }
    Write-Status 'NOT-SIGNED-IN' @($seen)
    exit 1
}

if ($Step -eq 'Choose') {
    if (-not $ControlName) { Write-Status 'REFUSED' @('-Step Choose needs -ControlName'); exit 4 }
    $waited = [System.Diagnostics.Stopwatch]::StartNew()
    while ($waited.Elapsed.TotalSeconds -lt $WaitSeconds) {
        # Outlook's own questions are ordinary dialogs, whose buttons UI Automation shows as panes that cannot
        # be pressed.
        $questions = @(Get-TopWindows | Where-Object { $_.Process -eq 'OUTLOOK' -and $_.Class -eq '#32770' -and -not $_.Offscreen })
        foreach ($w in @(Find-PageWindow 'Any') + $questions) {
            # NetUI shows its controls only while its window is active.
            Bring-ToFront $w
            foreach ($e in (Get-Descendants $w.Element)) {
                try { $c = $e.Current } catch { continue }
                if (-not $c.IsEnabled) { continue }
                if (-not [string]::Equals($c.Name, $ControlName, [StringComparison]::OrdinalIgnoreCase)) { continue }

                # A check box is cleared and never ticked. The one this flow meets is Outlook's "Set up Outlook
                # Mobile on my phone, too", which would send the account's owner to a page for a phone.
                $toggle = $null
                try { $toggle = $e.GetCurrentPattern([System.Windows.Automation.TogglePattern]::Pattern) } catch { }
                if ($null -ne $toggle) {
                    $before = $toggle.Current.ToggleState
                    if ($before -eq [System.Windows.Automation.ToggleState]::On) { $toggle.Toggle() }
                    Start-Sleep -Milliseconds 500
                    $after = $toggle.Current.ToggleState
                    if ($after -ne [System.Windows.Automation.ToggleState]::Off) {
                        Write-Status 'UNEXPECTED' @("check box '$($c.Name)' reads $after after clearing")
                        exit 2
                    }
                    Write-Status 'DONE' @("CLEARED check box '$($c.Name)' (was $before) in '$(Short $w.Name)' ($($w.Process))")
                    exit 0
                }

                $invoke = $null
                try { $invoke = $e.GetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern) } catch { }
                if ($null -eq $invoke) { continue }
                # Described before it is pressed: afterwards its page is usually gone, and every read of a
                # property fails.
                $what = ('INVOKED {0} "{1}" aid="{2}" in "{3}" ({4})' -f $c.ControlType.ProgrammaticName.Replace('ControlType.', ''), $c.Name, $c.AutomationId, (Short $w.Name), $w.Process)
                Bring-ToFront $w
                $invoke.Invoke()
                Start-Sleep -Seconds 2
                Write-Status 'DONE' @($what)
                exit 0
            }

            # For NetUI and for Outlook's questions: the same name, through MSAA.
            if ($w.Class -notin @('NUIDialog', '#32770')) { continue }
            foreach ($n in (Get-MsaaNodes $w)) {
                if (-not [string]::Equals($n.Name, $ControlName, [StringComparison]::OrdinalIgnoreCase)) { continue }
                if (($n.State -band ($MsaaStateUnavailable -bor $MsaaStateInvisible)) -ne 0) { continue }
                if ($n.Role -eq $MsaaRoleCheckButton) {
                    $wasChecked = (($n.State -band $MsaaStateChecked) -ne 0)
                    if ($wasChecked) { [OutlookAI.SignInWindow]::DoDefault($n) }
                    Start-Sleep -Milliseconds 700
                    $now = [OutlookAI.SignInWindow]::StateOf($n)
                    if ($now -lt 0 -or ($now -band $MsaaStateChecked) -ne 0) {
                        Write-Status 'UNEXPECTED' @("check box '$($n.Name)' still reads checked (MSAA state $now) after clearing")
                        exit 2
                    }
                    Write-Status 'DONE' @("CLEARED check box '$($n.Name)' through MSAA (was checked: $wasChecked) in '$(Short $w.Name)'")
                    exit 0
                }
                if ($n.Role -eq $MsaaRolePushButton) {
                    $what = "INVOKED button '$($n.Name)' through MSAA in '$(Short $w.Name)' ($($w.Process))"
                    [OutlookAI.SignInWindow]::DoDefault($n)
                    Start-Sleep -Seconds 2
                    Write-Status 'DONE' @($what)
                    exit 0
                }
            }
        }
        Start-Sleep -Seconds 2
    }
    Write-Status 'NOT-FOUND' @("no enabled, invokable control named '$ControlName' on any sign-in or setup window within $WaitSeconds s", (Describe-Focus).Text)
    exit 3
}

# ---- Address, Password, Code: focus the field, check the focus, watch it ----
$waited = [System.Diagnostics.Stopwatch]::StartNew()
$window = $null
$field = $null
while ($waited.Elapsed.TotalSeconds -lt $WaitSeconds -and $null -eq $field) {
    foreach ($w in (Find-PageWindow $Step)) {
        # Outlook's NetUI dialogs show their controls to UI Automation only while they are the active window,
        # so each candidate comes to the front before it is searched.
        Bring-ToFront $w
        $f = Find-Field $w $Step
        if ($null -ne $f) { $window = $w; $field = $f; break }
    }
    if ($null -eq $field) { Start-Sleep -Seconds 2 }
}
if ($null -eq $field) {
    # Which windows were there, without their titles: a title can hold an address.
    $seen = @(Get-TopWindows | ForEach-Object { '{0}/{1}{2}' -f $_.Process, $_.Class, $(if ($_.Offscreen) { ' off screen' }) })
    Write-Status 'NOT-FOUND' @("no $Step field on any sign-in or setup window within $WaitSeconds s", "windows: $($seen -join ', ')", (Describe-Focus).Text)
    exit 3
}

Bring-ToFront $window
try { $field.SetFocus() } catch { }
Start-Sleep -Milliseconds 500

# The address box must be empty before the host types: an address typed behind another one is a third that
# nobody meant. A box that cannot be emptied stops the step with nothing typed. An empty NetUITextbox reports
# its hint as its value, and that hint is its own name ("Email address"), so a value equal to the name is an
# empty box.
function Test-AddressBoxEmpty($Field, $ValuePattern) {
    $current = [string]$ValuePattern.Current.Value
    if ([string]::IsNullOrEmpty($current)) { return $true }
    return [string]::Equals($current.Trim(), ([string]$Field.Current.Name).Trim(), [StringComparison]::OrdinalIgnoreCase)
}
if ($Step -eq 'Address') {
    $value = $null
    try { $value = $field.GetCurrentPattern([System.Windows.Automation.ValuePattern]::Pattern) } catch { $value = $null }
    if ($null -ne $value -and -not (Test-AddressBoxEmpty $field $value)) {
        try { $value.SetValue('') } catch { }
        Start-Sleep -Milliseconds 400
        if (-not (Test-AddressBoxEmpty $field $value)) {
            Write-Status 'REFUSED' @('the address box holds text that could not be cleared - nothing typed', (Describe-Focus).Text)
            exit 4
        }
        try { $field.SetFocus() } catch { }
        Start-Sleep -Milliseconds 300
    }
}

function Test-FocusOnField {
    $focus = Describe-Focus
    $ok = $false
    if ($null -ne $focus.Element) {
        $same = $false
        try { $same = [System.Windows.Automation.Automation]::Compare($focus.Element, $field) } catch { }
        $inWindow = ($focus.Foreground -eq [int64]$window.Handle) -or ($focus.TopHandle -eq [int64]$window.Handle)
        switch ($Step) {
            'Password' { $ok = $focus.IsPassword -and ($same -or $inWindow) }
            'Address' {
                if ($Browser) { $ok = (-not $focus.IsPassword) -and ($same -or ($inWindow -and $focus.Aid -eq 'i0116')) }
                else { $ok = (-not $focus.IsPassword) -and ($same -or ($inWindow -and @('RICHEDIT60W', 'NetUITextbox') -contains $focus.Class)) }
            }
            default { $ok = $same -or ($inWindow -and $focus.Class -eq $field.Current.ClassName -and $focus.Aid -eq $field.Current.AutomationId) }
        }
    }
    return [pscustomobject]@{ Ok = $ok; Focus = $focus }
}

$check = Test-FocusOnField
if (-not $check.Ok) {
    Write-Status 'LOST-FOCUS' @(('window "{0}" ({1}) handle={2}' -f (Short $window.Name), $window.Process, $window.Handle), 'the field could not be given the focus', $check.Focus.Text)
    exit 2
}
Write-Status 'READY' @(('window "{0}" ({1}) handle={2}' -f (Short $window.Name), $window.Process, $window.Handle), $check.Focus.Text)

# Watch the focus until the host writes the .go file (it has typed), or until the time is up.
$held = [System.Diagnostics.Stopwatch]::StartNew()
while ($held.Elapsed.TotalSeconds -lt $HoldSeconds) {
    if (Test-Path -LiteralPath $goPath) {
        Write-Status 'DONE' @('the host typed while the focus was held', (Describe-Focus).Text)
        exit 0
    }
    $check = Test-FocusOnField
    if (-not $check.Ok) {
        # It also reads as lost when the page moved on because the host typed and pressed Enter. The host tells
        # the two apart by the order of its own .go and this line.
        Write-Status 'LOST-FOCUS' @('the focus moved while held', $check.Focus.Text)
        exit 2
    }
    Start-Sleep -Milliseconds 250
}
Write-Status 'TIMEOUT' @("the host did not type within $HoldSeconds s", (Describe-Focus).Text)
exit 1
