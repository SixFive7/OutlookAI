# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1
<#
.SYNOPSIS
    Makes Outlook on an offline test guest answer programs without its prompt "A program is trying to access email address
    information stored in Outlook" (the Object Model Guard), through Outlook's security Group Policy. -Verify then shows
    that a program can read Account.SmtpAddress without that prompt.

.DESCRIPTION
    Runs on a test guest, in Windows PowerShell 5.1. Never run it on a PC with real mail on it, where that prompt protects
    the mail; it refuses there.

    Why it is needed: a program outside Outlook may read guarded members (Account.SmtpAddress, MailItem.Body, Recipients,
    PropertyAccessor and more) without a prompt only while Windows Security Center reports the antivirus as "Good" [1]. The
    guests have no network, so Defender's signatures are out of date. Every program that reads such a member, the MCP
    server included, then waits behind a modal Allow / Deny prompt that nobody on a guest answers. On a PC whose antivirus
    is current there is no such prompt, so with these values a guest behaves as such a PC does.

    Write the values before anything on the guest reads a guarded member. That Security Center says "signatures up to date"
    (productState 0x061100) does not show that they can wait: a guest said so, and about two minutes after its next start
    the prompt came all the same.

    What -Execute writes, in HKCU\Software\Policies\Microsoft\Office\16.0\Outlook\Security, all REG_DWORD:

      AdminSecurityMode                    3   "Use the security policy from the GPO settings" [2]. Without it Outlook
                                               reads none of the values below [3].
      PromptOOMAddressInformationAccess    2   reading address information, such as Account.SmtpAddress
      PromptOOMAddressBookAccess           2   accessing an address book
      PromptOOMSend                        2   sending items
      PromptOOMMeetingTaskRequestResponse  2   responding to meeting and task requests
      PromptOOMSaveAs                      2   the Save As command
      PromptOOMFormulaAccess               2   UserProperty.Formula
      PromptOOMAddressUserPropertyFind     2   address information through UserProperties.Find
      PromptOOMCustomAction                2   custom actions of the object model

    For a PromptOOM* value Microsoft documents 0, automatically deny; 1, prompt the user (the default); and 2,
    automatically approve [2]. These are all the categories it documents for the object model. The three Simple MAPI
    prompts are left out: that page says they "were not added to the product", and nothing here uses Simple MAPI.

    Why not the machine-wide setting ObjectModelGuard = 2 under HKLM\SOFTWARE\Microsoft\Office\16.0\Outlook\Security [4]:
    that turns the guard off as a whole, where these values approve each category by name. Outlook's Trust Center page can
    change it, and cannot change a policy. And a Click-to-Run Office, which the guests have, keeps a second copy of that
    part of the registry; which of the two it reads for this was not tested. That these values hold for one user only
    takes nothing away: a guest has one.

    What -Verify does: reading the values back would show only that they were written, not that Outlook reads them. So it
    attaches to the running Outlook from a child job and reads Account.SmtpAddress of every account, while it watches for
    the prompt. It says one of:

      NO-PROMPT       Every account's address came back within -TimeoutSeconds, and no prompt came up. Exit 0.
      PROMPTED        The prompt came up. It answers Deny, which grants nothing, so that the prompt does not stay. Exit 1.
      TIMED-OUT       No prompt, and no address for one or more accounts within -TimeoutSeconds. It stops its own child
                      job and never Outlook. Exit 1.
      NOT-VERIFIABLE  It runs in session 0, Outlook is not running, a second Outlook stayed after the attach, or the
                      profile has no account. Exit 2.

    Run -Verify at the integrity level Outlook runs at, because an elevated caller cannot attach to an Outlook that is not
    elevated. Register-InteractiveTask.ps1 does both: -RunLevel Limited for an Outlook started by
    Start-OutlookUnelevated.ps1, and its default for one that was started elevated.

    -Verify reads no mail, writes nothing, and never starts or stops Outlook. Start Outlook first, on a profile with a mail
    account.

    Keep OutlookMapiInterop.ps1, ScriptHelpers.ps1 and NativeWindows.cs beside this script on the guest.

    Sources:
      [1] Security Behavior of the Outlook Object Model:
          https://learn.microsoft.com/en-us/office/vba/outlook/how-to/security/security-behavior-of-the-outlook-object-model
      [2] Information about e-mail security settings (KB 926512):
          https://learn.microsoft.com/en-us/microsoft-365-apps/outlook/email-security/email-security-settings
      [3] List of settings for the Microsoft 365 Apps for Enterprise security baseline in Intune, "Security Form Settings":
          https://learn.microsoft.com/en-us/intune/device-security/security-baselines/ref-v2-office-settings
      [4] A program is trying to send an e-mail message on your behalf (KB 3189806):
          https://learn.microsoft.com/en-us/troubleshoot/outlook/security/a-program-is-trying-to-send-an-email-message-on-your-behalf

.PARAMETER Execute
    Writes the nine values. Refused while OUTLOOK.EXE runs, because Outlook reads its security policy when it starts.

.PARAMETER Revert
    With -Execute: removes the nine values instead, and nothing else in that key.

.PARAMETER Verify
    Shows whether a program can read an address without the prompt. Runs on the desktop, with Outlook running on a profile
    with a mail account.

.PARAMETER TimeoutSeconds
    How long -Verify waits for the addresses. A running Outlook answers in well under a second; the default leaves room for
    one that has only just started.

.PARAMETER OfficeVersion
    The Office version whose key is written. 16.0 is Outlook 2016 up to LTSC 2024.

.PARAMETER SelfTest
    Checks the decisions on made-up input, and this file itself. Needs no guest, no registry and no Outlook.

.PARAMETER ExpectedUser
    The users the guest guard accepts (Assert-TestbedGuest in OutlookMapiInterop.ps1).

.PARAMETER ExpectedComputerNamePrefix
    What a test guest's computer name starts with. Any other computer is refused.

.PARAMETER LogPath
    This script's log.

.EXAMPLE
    .\Set-OutlookProgrammaticAccess.ps1                  # says what it would write
    .\Set-OutlookProgrammaticAccess.ps1 -Execute         # with Outlook closed
    .\Register-InteractiveTask.ps1 -Script "& 'C:\OutlookAI-Q5\Set-OutlookProgrammaticAccess.ps1' -Verify"
#>
[CmdletBinding()]
param(
    [switch]   $Execute,
    [switch]   $Revert,
    [switch]   $Verify,
    [switch]   $SelfTest,
    [int]      $TimeoutSeconds             = 90,
    [string]   $OfficeVersion              = '16.0',
    [string[]] $ExpectedUser               = @('vmadmin'),
    [string]   $ExpectedComputerNamePrefix = 'OAI-',
    [string]   $LogPath                    = 'C:\OutlookAI-Q5\set-outlook-programmatic-access.log'
)

$ErrorActionPreference = 'Stop'

# Everything this script writes: nine values in one key of the user's own registry.
$PolicySubKey = "Software\Policies\Microsoft\Office\$OfficeVersion\Outlook\Security"

$PolicyValues = @(
    @{ Name = 'AdminSecurityMode';                   Data = 3; Why = 'Use the security policy from the GPO settings - required for every value below to be read [MS-DOC 2, 3]' }
    @{ Name = 'PromptOOMAddressInformationAccess';   Data = 2; Why = 'reading address information (Account.SmtpAddress, Recipient.Address, ...) - automatically approve' }
    @{ Name = 'PromptOOMAddressBookAccess';          Data = 2; Why = 'accessing an address book - automatically approve' }
    @{ Name = 'PromptOOMSend';                       Data = 2; Why = 'sending items - automatically approve' }
    @{ Name = 'PromptOOMMeetingTaskRequestResponse'; Data = 2; Why = 'responding to meeting and task requests - automatically approve' }
    @{ Name = 'PromptOOMSaveAs';                     Data = 2; Why = 'the Save As command - automatically approve' }
    @{ Name = 'PromptOOMFormulaAccess';              Data = 2; Why = 'UserProperty.Formula - automatically approve' }
    @{ Name = 'PromptOOMAddressUserPropertyFind';    Data = 2; Why = 'address information through UserProperties.Find - automatically approve' }
    @{ Name = 'PromptOOMCustomAction';               Data = 2; Why = 'object model custom actions - automatically approve' }
)

# What Microsoft documents for the data of a PromptOOM* value.
$PromptMeaning = @{ 0 = 'Automatically deny'; 1 = 'Prompt user (the default)'; 2 = 'Automatically approve' }

$VerdictOk        = 'NO-PROMPT'
$VerdictPrompted  = 'PROMPTED'
$VerdictTimedOut  = 'TIMED-OUT'
$VerdictNotHere   = 'NOT-VERIFIABLE'

# ---- Decisions, made from their arguments alone. The self-test checks them.

# Problems with what was read back, one string each. $Observed maps a value name to
# @{ Kind = <RegistryValueKind name, or $null when absent>; Data = <the data> }.
function Get-PolicyProblems {
    param([Parameter(Mandatory = $true)] [object[]] $Wanted, [Parameter(Mandatory = $true)] [hashtable] $Observed)
    $problems = @()
    foreach ($w in $Wanted) {
        $o = $Observed[$w.Name]
        if ($null -eq $o -or $null -eq $o.Kind) { $problems += "$($w.Name) is absent (wanted REG_DWORD $($w.Data))"; continue }
        if ([string]$o.Kind -cne 'DWord') { $problems += "$($w.Name) is a $($o.Kind), not a REG_DWORD"; continue }
        if ([int]$o.Data -ne [int]$w.Data) { $problems += "$($w.Name) = $($o.Data), wanted $($w.Data)" }
    }
    return ,$problems
}

# The verdict of -Verify. A prompt comes first, also when the reads returned: it can have been answered meanwhile.
function Get-VerifyVerdict {
    param(
        [int]    $SessionId,
        [bool]   $OutlookRunning,
        [bool]   $AttachStartedAnother,
        [bool]   $PromptSeen,
        [bool]   $JobFinished,
        [int]    $AccountCount,
        [int]    $NonEmptySmtpCount,
        [string] $JobError
    )
    if ($SessionId -eq 0)         { return $VerdictNotHere }
    if (-not $OutlookRunning)     { return $VerdictNotHere }
    if ($PromptSeen)              { return $VerdictPrompted }
    if ($AttachStartedAnother)    { return $VerdictNotHere }
    if (-not $JobFinished)        { return $VerdictTimedOut }
    if ($JobError)                { return $VerdictNotHere }
    if ($AccountCount -lt 1)      { return $VerdictNotHere }
    if ($NonEmptySmtpCount -ne $AccountCount) { return $VerdictTimedOut }
    return $VerdictOk
}

# The OUTLOOK.EXE processes that are there after the reads and were not before. When a second process attaches to an
# Outlook that was started as a program, COM starts an 'OUTLOOK.EXE -Embedding' that hands the request to the running one
# and exits within seconds. So judge this only after that one has had time to go.
function Get-LastingNewPids {
    param([int[]] $Before, [int[]] $After)
    return ,@($After | Where-Object { $Before -notcontains $_ } | Sort-Object)
}

# Whether a text is that of the Object Model Guard's prompt, which always starts with "A program is trying to". Not by
# -like, where a bracket in the pattern stands for a set of characters.
function Test-IsGuardPromptText {
    param([string] $Text)
    if (-not $Text) { return $false }
    return $Text.TrimStart().StartsWith('A program is trying to', [System.StringComparison]::Ordinal)
}

# The antivirus' productState as Windows Security Center gives it, for the log only. Its low byte tells the state of the
# signatures: 0x00 up to date, 0x10 out of date.
function Format-WscState {
    param([int] $ProductState)
    $sig = 'unknown'
    if (($ProductState -band 0xFF) -eq 0x00) { $sig = 'signatures up to date' }
    if (($ProductState -band 0xFF) -eq 0x10) { $sig = 'signatures OUT OF DATE' }
    return ('0x{0:X6} ({1})' -f $ProductState, $sig)
}

# ---- The self-test. Uses no registry and no Outlook.
function Invoke-SelfTest {
    Start-SelfTest

    Write-Host '== the values are exactly the documented set =='
    Assert-SelfTestEqual 'nine values' 9 $PolicyValues.Count
    Assert-SelfTestEqual 'AdminSecurityMode is 3 (GPO settings)' 3 (($PolicyValues | Where-Object { $_.Name -ceq 'AdminSecurityMode' }).Data)
    $prompts = @($PolicyValues | Where-Object { $_.Name.StartsWith('PromptOOM', [System.StringComparison]::Ordinal) })
    Assert-SelfTestEqual 'eight PromptOOM* values' 8 $prompts.Count
    Assert-SelfTestEqual 'every PromptOOM* value is 2 = Automatically approve' 'Automatically approve' (@($prompts | ForEach-Object { $PromptMeaning[[int]$_.Data] } | Sort-Object -Unique) -join ',')
    Assert-SelfTestEqual 'no value name repeats' 9 (@($PolicyValues | ForEach-Object { $_.Name.ToLowerInvariant() } | Sort-Object -Unique).Count)
    Assert-SelfTestEqual 'no Simple MAPI value (KB 926512: not in the product)' 0 (@($PolicyValues | Where-Object { $_.Name.Contains('SimpleMAPI') }).Count)
    Assert-SelfTestEqual 'the key is the 16.0 per-user POLICY key' 'Software\Policies\Microsoft\Office\16.0\Outlook\Security' $PolicySubKey
    Assert-SelfTestEqual 'PromptOOMAddressInformationAccess is set (the measured trigger)' 1 (@($PolicyValues | Where-Object { $_.Name -ceq 'PromptOOMAddressInformationAccess' }).Count)
    Assert-SelfTestEqual 'PromptOOMSend is set (the product''s own send)' 1 (@($PolicyValues | Where-Object { $_.Name -ceq 'PromptOOMSend' }).Count)

    Write-Host '== reading the values back =='
    $good = @{}
    foreach ($v in $PolicyValues) { $good[$v.Name] = @{ Kind = 'DWord'; Data = $v.Data } }
    Assert-SelfTestEqual 'all nine present and right: no problem' 0 (Get-PolicyProblems -Wanted $PolicyValues -Observed $good).Count
    $missing = $good.Clone(); $missing.Remove('AdminSecurityMode')
    Assert-SelfTestEqual 'AdminSecurityMode absent is named' @('AdminSecurityMode is absent (wanted REG_DWORD 3)') (Get-PolicyProblems -Wanted $PolicyValues -Observed $missing)
    $wrongKind = $good.Clone(); $wrongKind['PromptOOMSend'] = @{ Kind = 'String'; Data = '2' }
    Assert-SelfTestEqual 'a REG_SZ "2" is not a DWORD' @('PromptOOMSend is a String, not a REG_DWORD') (Get-PolicyProblems -Wanted $PolicyValues -Observed $wrongKind)
    $wrongData = $good.Clone(); $wrongData['PromptOOMSaveAs'] = @{ Kind = 'DWord'; Data = 1 }
    Assert-SelfTestEqual 'Prompt user (1) is a problem' @('PromptOOMSaveAs = 1, wanted 2') (Get-PolicyProblems -Wanted $PolicyValues -Observed $wrongData)
    $absentKind = $good.Clone(); $absentKind['PromptOOMCustomAction'] = @{ Kind = $null; Data = $null }
    Assert-SelfTestEqual 'a null kind reads as absent' @('PromptOOMCustomAction is absent (wanted REG_DWORD 2)') (Get-PolicyProblems -Wanted $PolicyValues -Observed $absentKind)

    Write-Host '== the verdict =='
    Assert-SelfTestEqual 'all read, no prompt' $VerdictOk (Get-VerifyVerdict -SessionId 1 -OutlookRunning $true -AttachStartedAnother $false -PromptSeen $false -JobFinished $true -AccountCount 2 -NonEmptySmtpCount 2 -JobError '')
    Assert-SelfTestEqual 'a prompt wins over reads that returned' $VerdictPrompted (Get-VerifyVerdict -SessionId 1 -OutlookRunning $true -AttachStartedAnother $false -PromptSeen $true -JobFinished $true -AccountCount 1 -NonEmptySmtpCount 1 -JobError '')
    Assert-SelfTestEqual 'a prompt while still blocked' $VerdictPrompted (Get-VerifyVerdict -SessionId 1 -OutlookRunning $true -AttachStartedAnother $false -PromptSeen $true -JobFinished $false -AccountCount 0 -NonEmptySmtpCount 0 -JobError '')
    Assert-SelfTestEqual 'no answer and no prompt' $VerdictTimedOut (Get-VerifyVerdict -SessionId 1 -OutlookRunning $true -AttachStartedAnother $false -PromptSeen $false -JobFinished $false -AccountCount 0 -NonEmptySmtpCount 0 -JobError '')
    Assert-SelfTestEqual 'an empty SmtpAddress is not a pass' $VerdictTimedOut (Get-VerifyVerdict -SessionId 1 -OutlookRunning $true -AttachStartedAnother $false -PromptSeen $false -JobFinished $true -AccountCount 2 -NonEmptySmtpCount 1 -JobError '')
    Assert-SelfTestEqual 'session 0 cannot verify' $VerdictNotHere (Get-VerifyVerdict -SessionId 0 -OutlookRunning $true -AttachStartedAnother $false -PromptSeen $false -JobFinished $true -AccountCount 1 -NonEmptySmtpCount 1 -JobError '')
    Assert-SelfTestEqual 'Outlook not running cannot verify' $VerdictNotHere (Get-VerifyVerdict -SessionId 1 -OutlookRunning $false -AttachStartedAnother $false -PromptSeen $false -JobFinished $false -AccountCount 0 -NonEmptySmtpCount 0 -JobError '')
    Assert-SelfTestEqual 'an attach that left a second Outlook running cannot verify' $VerdictNotHere (Get-VerifyVerdict -SessionId 1 -OutlookRunning $true -AttachStartedAnother $true -PromptSeen $false -JobFinished $true -AccountCount 1 -NonEmptySmtpCount 1 -JobError '')
    Assert-SelfTestEqual 'a prompt is still the finding when a second Outlook stayed' $VerdictPrompted (Get-VerifyVerdict -SessionId 1 -OutlookRunning $true -AttachStartedAnother $true -PromptSeen $true -JobFinished $true -AccountCount 1 -NonEmptySmtpCount 1 -JobError '')
    Assert-SelfTestEqual 'a transient Outlook that went away again is not a second one' @() (Get-LastingNewPids -Before @(1468) -After @(1468))
    Assert-SelfTestEqual 'a pid that stayed is named' @('524') (Get-LastingNewPids -Before @(1468) -After @(524, 1468))
    Assert-SelfTestEqual 'a profile with no account cannot verify' $VerdictNotHere (Get-VerifyVerdict -SessionId 1 -OutlookRunning $true -AttachStartedAnother $false -PromptSeen $false -JobFinished $true -AccountCount 0 -NonEmptySmtpCount 0 -JobError '')
    Assert-SelfTestEqual 'a COM error cannot verify' $VerdictNotHere (Get-VerifyVerdict -SessionId 1 -OutlookRunning $true -AttachStartedAnother $false -PromptSeen $false -JobFinished $true -AccountCount 1 -NonEmptySmtpCount 0 -JobError 'boom')

    Write-Host '== recognising a guard prompt =='
    Assert-SelfTestEqual 'the address prompt' $true (Test-IsGuardPromptText 'A program is trying to access email address information stored in Outlook. If this is unexpected, click Deny')
    Assert-SelfTestEqual 'the send prompt' $true (Test-IsGuardPromptText 'A program is trying to send an e-mail message on your behalf.')
    Assert-SelfTestEqual 'the POP3 logon dialog is not one' $false (Test-IsGuardPromptText 'Enter your user name and password for the following server.')
    Assert-SelfTestEqual 'empty text is not one' $false (Test-IsGuardPromptText '')
    Assert-SelfTestEqual 'a bracketed text is not matched as a wildcard' $false (Test-IsGuardPromptText '[A program is trying to]')

    Write-Host '== the guard =='
    Assert-SelfTestEqual 'vmadmin on OAI-UNINDEXED passes' $true (Test-GuestIdentity -UserName 'vmadmin' -ComputerName 'OAI-UNINDEXED' -Users @('vmadmin') -Prefix 'OAI-')
    Assert-SelfTestEqual 'the maintainer workstation is refused' $false (Test-GuestIdentity -UserName 'devuser' -ComputerName 'DEV-PC' -Users @('vmadmin') -Prefix 'OAI-')
    Assert-SelfTestEqual 'vmadmin on a machine not named OAI-* is refused' $false (Test-GuestIdentity -UserName 'vmadmin' -ComputerName 'DEV-PC' -Users @('vmadmin') -Prefix 'OAI-')
    Assert-SelfTestEqual 'an empty prefix refuses everything' $false (Test-GuestIdentity -UserName 'vmadmin' -ComputerName 'OAI-UNINDEXED' -Users @('vmadmin') -Prefix '')

    Write-Host '== WSC context decoding =='
    Assert-SelfTestEqual 'the guests state (0x061110)' '0x061110 (signatures OUT OF DATE)' (Format-WscState 397584)
    Assert-SelfTestEqual 'a current Defender (0x061100)' '0x061100 (signatures up to date)' (Format-WscState 397568)

    Write-Host '== this file =='
    $parseErrors = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($PSCommandPath, [ref]$null, [ref]$parseErrors)
    Assert-SelfTestEqual 'it parses' 0 @($parseErrors).Count
    $newItems = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'New-Item' }, $true))
    # New-Item -Force on a registry key that exists deletes every value in it. RegistryKey.CreateSubKey, which this script
    # uses, opens such a key and leaves its values.
    Assert-SelfTestEqual 'no New-Item anywhere (CreateSubKey never empties a key)' 0 $newItems.Count
    $bytes = [System.IO.File]::ReadAllBytes($PSCommandPath)
    Assert-SelfTestEqual 'pure ASCII (Windows PowerShell 5.1 reads a BOM-less file as ANSI)' 0 (@($bytes | Where-Object { $_ -gt 127 }).Count)
    $kills = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and @('Stop-Process', 'taskkill', 'taskkill.exe') -contains $n.GetCommandName() }, $true))
    Assert-SelfTestEqual 'nothing here can kill a process (Outlook least of all)' 0 $kills.Count
    $quits = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and $n.Member.Extent.Text -eq 'Quit' }, $true))
    Assert-SelfTestEqual 'nothing here quits Outlook' 0 $quits.Count

    Add-GuardWinType
    Assert-SelfTestEqual 'the guard prompt''s window walk compiles with Core''s NativeWindows.cs, in this shell' 'OutlookAITestbed.GuardWin' ([string]('OutlookAITestbed.GuardWin' -as [type]))
    Write-Host ''
    Write-Host 'NOT COVERED HERE - only a guest can settle these (see the banner for what a guest settled):'
    Write-Host '  * that Outlook honours these values - -Verify on a guest is the proof, and a control run'
    Write-Host '    with the values absent is what shows the proof is not vacuous;'
    Write-Host '  * whether a RUNNING Outlook picks up a change - untested by design: -Execute refuses while'
    Write-Host '    Outlook runs, so the next start always comes after the write;'
    Write-Host '  * that the child job reached the Outlook under test - -Verify compares the OUTLOOK.EXE pid'
    Write-Host '    set before and 30 s after, and calls a second Outlook that stayed NOT-VERIFIABLE;'
    Write-Host '  * that Deny through WM_COMMAND dismisses a real guard prompt, and -Execute -Revert.'
    exit (Complete-SelfTest)
}

# Finds the guard's prompt among the windows of Outlook. Compiled once, together with Core's window calls
# (NativeWindows.cs), which it uses. Stands before the self-test, which compiles it too.
$script:GuardWinSource = @'
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;
using OutlookAI.Core.AddIn;
namespace OutlookAITestbed {
  public class GuardDialog { public IntPtr Dialog; public IntPtr Deny; public int DenyId; public uint Pid; public string Text; }
  public static class GuardWin {
    [DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr p, NativeWindows.EnumWindowsProc cb, IntPtr l);
    [DllImport("user32.dll")] static extern int GetDlgCtrlID(IntPtr h);
    [DllImport("user32.dll")] public static extern bool PostMessage(IntPtr h, uint msg, IntPtr w, IntPtr l);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern IntPtr SendMessageTimeout(IntPtr h, uint msg, IntPtr w, StringBuilder l, uint flags, uint timeout, out IntPtr result);
    static string Text(IntPtr h) { var sb = new StringBuilder(2048); IntPtr r; SendMessageTimeout(h, 0x000D, (IntPtr)2048, sb, 0x0002, 2000, out r); return sb.ToString(); }
    static string Cls(IntPtr h) { var c = new StringBuilder(256); NativeWindows.GetClassNameW(h, c, 256); return c.ToString(); }
    public static List<GuardDialog> Dialogs(uint[] pids) {
      var found = new List<GuardDialog>();
      var wanted = new HashSet<uint>(pids);
      NativeWindows.EnumWindows(delegate (IntPtr h, IntPtr l) {
        if (!NativeWindows.IsWindowVisible(h) || Cls(h) != "#32770") return true;
        uint pid; NativeWindows.GetWindowThreadProcessId(h, out pid);
        if (!wanted.Contains(pid)) return true;
        var d = new GuardDialog { Dialog = h, Pid = pid, Text = "" };
        EnumChildWindows(h, delegate (IntPtr k, IntPtr l2) {
          string c = Cls(k); string t = Text(k);
          if (c == "Button" && t.Replace("&", "") == "Deny") { d.Deny = k; d.DenyId = GetDlgCtrlID(k); }
          if (c == "Static" && t.Length > d.Text.Length) d.Text = t;
          return true;
        }, IntPtr.Zero);
        found.Add(d);
        return true;
      }, IntPtr.Zero);
      return found;
    }
  }
}
'@
function Add-GuardWinType {
    if (-not ('OutlookAITestbed.GuardWin' -as [type])) { Add-Type -TypeDefinition ($script:GuardWinSource + "`n" + (Get-NativeWindowsSource)) }
}

# Say, Test-GuestIdentity, Get-NativeWindowsSource and more. Loaded before the self-test, which uses them.
. (Join-Path $PSScriptRoot 'ScriptHelpers.ps1')

if ($SelfTest) { Invoke-SelfTest }

# ---- The guard comes first, before -Verify reads anything.
. "$PSScriptRoot\OutlookMapiInterop.ps1"
Assert-TestbedGuest -ExpectedUser $ExpectedUser
if (-not (Test-GuestIdentity -UserName $env:USERNAME -ComputerName $env:COMPUTERNAME -Users $ExpectedUser -Prefix $ExpectedComputerNamePrefix)) {
    throw "REFUSING TO RUN: the computer name '$env:COMPUTERNAME' does not start with '$ExpectedComputerNamePrefix'. The testbed guests are named OAI-* by Testbed/host/New-AnswerFile.ps1; this script disables Outlook's programmatic-access prompts and must never run anywhere else. If you named a guest differently, pass -ExpectedComputerNamePrefix. Do not widen the default."
}

# ---- Reading the machine.
function Read-PolicyValues {
    $observed = @{}
    $key = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey($PolicySubKey, $false)
    try {
        foreach ($v in $PolicyValues) {
            if ($null -eq $key) { $observed[$v.Name] = @{ Kind = $null; Data = $null }; continue }
            $names = @($key.GetValueNames())
            if ($names -notcontains $v.Name) { $observed[$v.Name] = @{ Kind = $null; Data = $null }; continue }
            $observed[$v.Name] = @{ Kind = [string]$key.GetValueKind($v.Name); Data = $key.GetValue($v.Name) }
        }
    }
    finally { if ($null -ne $key) { $key.Close() } }
    return $observed
}

function Show-PolicyState {
    param([hashtable] $Observed)
    foreach ($v in $PolicyValues) {
        $o = $Observed[$v.Name]
        if ($null -eq $o.Kind) { Say ("    {0,-36} absent" -f $v.Name) }
        else { Say ("    {0,-36} {1} {2}" -f $v.Name, $o.Kind, $o.Data) }
    }
}

function Get-WscSummary {
    try {
        $av = @(Get-CimInstance -Namespace 'root/SecurityCenter2' -ClassName 'AntivirusProduct' -ErrorAction Stop)
        if ($av.Count -eq 0) { return 'no antivirus product registered with Windows Security Center' }
        return (@($av | ForEach-Object { "$($_.displayName) " + (Format-WscState ([int]$_.productState)) }) -join '; ')
    }
    catch { return "Windows Security Center could not be read: $($_.Exception.Message)" }
}

# The guard prompts of Outlook that are open in this session: handle, message text, and the Deny button's handle and id.
function Find-GuardPrompt {
    Add-GuardWinType
    $pids = [uint32[]]@(Get-Process -Name 'OUTLOOK' -ErrorAction SilentlyContinue | ForEach-Object { [uint32]$_.Id })
    if ($pids.Count -eq 0) { return @() }
    return @([OutlookAITestbed.GuardWin]::Dialogs($pids) | Where-Object { Test-IsGuardPromptText $_.Text })
}

# Answers Deny, which grants nothing. The prompt ignores BM_CLICK while it is not the active window, so this sends the
# WM_COMMAND that its own Deny button would send.
function Deny-GuardPrompt {
    param($Prompt)
    if ($Prompt.Deny -eq [IntPtr]::Zero) { return $false }
    [void][OutlookAITestbed.GuardWin]::PostMessage($Prompt.Dialog, 0x0111, [IntPtr]$Prompt.DenyId, $Prompt.Deny)
    $t0 = Get-Date
    while (((Get-Date) - $t0).TotalSeconds -lt 20 -and [OutlookAI.Core.AddIn.NativeWindows]::IsWindow($Prompt.Dialog)) { Start-Sleep -Milliseconds 250 }
    return (-not [OutlookAI.Core.AddIn.NativeWindows]::IsWindow($Prompt.Dialog))
}

# ---- What each switch does.
function Show-Plan {
    Say 'PLAN. Dry run: nothing has been read or written.'
    Say "  key: HKCU\$PolicySubKey   (REG_DWORD values; the key is created only if it is missing, and never emptied)"
    foreach ($v in $PolicyValues) { Say ("    {0,-36} = {1}   {2}" -f $v.Name, $v.Data, $v.Why) }
    Say '  -Execute writes them (Outlook must be closed); -Verify proves them over COM in session 1.'
}

function Invoke-Execute {
    Assert-OutlookNotRunning 'Outlook reads its security policy when it starts, so the start that follows this write must come after it.'
    Say ("== Execute{0} ==" -f $(if ($Revert) { ' -Revert' } else { '' }))
    Say "  before:"
    Show-PolicyState -Observed (Read-PolicyValues)

    if ($Revert) {
        $key = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey($PolicySubKey, $true)
        if ($null -eq $key) { Say '  the key does not exist; nothing to remove.' }
        else {
            try {
                foreach ($v in $PolicyValues) {
                    if (@($key.GetValueNames()) -contains $v.Name) { $key.DeleteValue($v.Name); Say "  removed $($v.Name)" }
                }
            }
            finally { $key.Close() }
        }
        $after = Read-PolicyValues
        $left = @($PolicyValues | Where-Object { $null -ne $after[$_.Name].Kind })
        Say "  after:"
        Show-PolicyState -Observed $after
        if ($left.Count -gt 0) { Say "FAILED: $($left.Count) value(s) are still present."; exit 1 }
        Say 'REVERTED. Outlook falls back to its default Object Model Guard behaviour at its next start.'
        exit 0
    }

    # CreateSubKey creates the key, or opens the one that exists and leaves its values. New-Item -Force would delete them.
    $key = [Microsoft.Win32.Registry]::CurrentUser.CreateSubKey($PolicySubKey)
    try {
        foreach ($v in $PolicyValues) {
            $key.SetValue($v.Name, [int]$v.Data, [Microsoft.Win32.RegistryValueKind]::DWord)
            Say ("  set {0} = {1}" -f $v.Name, $v.Data)
        }
    }
    finally { $key.Close() }

    $after = Read-PolicyValues
    Say "  read back:"
    Show-PolicyState -Observed $after
    $problems = Get-PolicyProblems -Wanted $PolicyValues -Observed $after
    if ($problems.Count -gt 0) {
        foreach ($p in $problems) { Say "  FAIL $p" }
        exit 1
    }
    Say 'WRITTEN AND READ BACK. That proves the values exist, not that Outlook honours them. Start Outlook'
    Say 'on a profile with a mail account, in session 1, and run -Verify: that is the proof.'
    exit 0
}

function Invoke-Verify {
    $sid = [System.Diagnostics.Process]::GetCurrentProcess().SessionId
    Say '== Verify =='
    Say "  antivirus (Windows Security Center, context): $(Get-WscSummary)"
    $observed = Read-PolicyValues
    Say '  policy values (context, not the verdict):'
    Show-PolicyState -Observed $observed
    $problems = Get-PolicyProblems -Wanted $PolicyValues -Observed $observed
    foreach ($p in $problems) { Say "  NOTE $p" }

    $pidsBefore = @(Get-Process -Name 'OUTLOOK' -ErrorAction SilentlyContinue | ForEach-Object { $_.Id } | Sort-Object)
    $running = ($pidsBefore.Count -gt 0)
    if ($sid -eq 0 -or -not $running) {
        $v = Get-VerifyVerdict -SessionId $sid -OutlookRunning $running -AttachStartedAnother $false -PromptSeen $false -JobFinished $false -AccountCount 0 -NonEmptySmtpCount 0 -JobError ''
        if ($sid -eq 0) { Say '  this is session 0: Outlook cannot be driven here. Run -Verify through Register-InteractiveTask.ps1.' }
        if (-not $running) { Say '  OUTLOOK.EXE is not running. This script never starts it: start it on a profile with a mail account first.' }
        Say "VERDICT: $v"
        exit 2
    }
    $openBefore = @(Find-GuardPrompt)
    if ($openBefore.Count -gt 0) {
        Say "  a guard prompt was ALREADY open before this run: '$($openBefore[0].Text)'"
        Say "VERDICT: $VerdictPrompted"
        Say '  It was left alone: this run did not raise it, so its caller may still be waiting on it.'
        exit 1
    }

    # A child job reads, so a call that waits behind a prompt blocks the job and not this process, which looks for the
    # prompt.
    $reader = {
        $ErrorActionPreference = 'Stop'
        $r = [ordered]@{ PidsAfterAttach = @(); Profile = ''; Accounts = @(); Error = '' }
        $app = $null; $ns = $null; $accounts = $null; $held = @()
        try {
            $app = New-Object -ComObject Outlook.Application
            $r.PidsAfterAttach = @(Get-Process -Name 'OUTLOOK' -ErrorAction SilentlyContinue | ForEach-Object { $_.Id } | Sort-Object)
            $ns = $app.GetNamespace('MAPI')
            $r.Profile = [string]$ns.CurrentProfileName
            $accounts = $ns.Accounts
            for ($i = 1; $i -le $accounts.Count; $i++) {
                $a = $accounts.Item($i); $held += $a
                $t0 = [DateTime]::UtcNow
                $smtp = [string]$a.SmtpAddress      # the guarded read
                $ms = [int]([DateTime]::UtcNow - $t0).TotalMilliseconds
                $r.Accounts += [pscustomobject]@{ DisplayName = [string]$a.DisplayName; SmtpAddress = $smtp; Ms = $ms }
            }
        }
        catch { $r.Error = $_.Exception.Message }
        finally {
            foreach ($x in (@($held) + @($accounts, $ns, $app))) { if ($null -ne $x) { try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($x) } catch { } } }
            [GC]::Collect(); [GC]::WaitForPendingFinalizers()
        }
        [pscustomobject]$r
    }

    Say ("  reading Account.SmtpAddress over COM from a child job; deadline {0} s; Outlook pid(s) {1}" -f $TimeoutSeconds, ($pidsBefore -join ','))
    $started = Get-Date
    $job = Start-Job -ScriptBlock $reader
    $prompt = $null
    $deadline = $started.AddSeconds($TimeoutSeconds)
    while ((Get-Date) -lt $deadline) {
        if (@('Completed', 'Failed', 'Stopped') -contains [string]$job.State) { break }
        $seen = @(Find-GuardPrompt)
        if ($seen.Count -gt 0) { $prompt = $seen[0]; break }
        Start-Sleep -Milliseconds 250
    }
    if ($null -ne $prompt) {
        Say ("  GUARD PROMPT after {0:N1} s: '{1}'" -f ((Get-Date) - $started).TotalSeconds, $prompt.Text)
        if (Deny-GuardPrompt -Prompt $prompt) { Say '  answered Deny (grants nothing); the prompt is gone.' }
        else { Say '  COULD NOT answer it - the prompt is STILL OPEN on the guest desktop.' }
        [void](Wait-Job -Job $job -Timeout 30)
    }
    $finished = (@('Completed', 'Failed', 'Stopped') -contains [string]$job.State)
    $result = $null
    if ($finished) { $result = Receive-Job -Job $job -ErrorAction SilentlyContinue | Select-Object -Last 1 }
    else { Stop-Job -Job $job }
    Remove-Job -Job $job -Force
    $elapsed = ((Get-Date) - $started).TotalSeconds

    # The OUTLOOK.EXE that COM starts for the attach is gone within seconds (see Get-LastingNewPids). One that is still
    # there after this wait is a second Outlook, and the answers may have come from that one.
    $lasting = @()
    $settle = (Get-Date).AddSeconds(30)
    do {
        $now = @(Get-Process -Name 'OUTLOOK' -ErrorAction SilentlyContinue | ForEach-Object { $_.Id } | Sort-Object)
        $lasting = Get-LastingNewPids -Before $pidsBefore -After $now
        if ($lasting.Count -eq 0) { break }
        Start-Sleep -Milliseconds 500
    } while ((Get-Date) -lt $settle)
    $another = ($lasting.Count -gt 0)
    if ($null -ne $result) {
        $transient = Get-LastingNewPids -Before $pidsBefore -After @($result.PidsAfterAttach)
        if ($transient.Count -gt 0 -and -not $another) { Say ("  the attach launched a transient OUTLOOK.EXE (pid {0}) that handed off to pid {1} and exited" -f ($transient -join ','), ($pidsBefore -join ',')) }
    }
    if ($another) { Say ("  a SECOND OUTLOOK.EXE is still running after 30 s (pid {0}) - the reads may not have come from the Outlook under test" -f ($lasting -join ',')) }

    $accountCount = 0; $nonEmpty = 0; $jobError = ''
    if ($null -ne $result) {
        $jobError = [string]$result.Error
        Say ("  profile '{0}', {1} account(s), {2:N1} s in all" -f $result.Profile, @($result.Accounts).Count, $elapsed)
        foreach ($a in @($result.Accounts)) {
            Say ("    account '{0}'  SmtpAddress='{1}'  ({2} ms)" -f $a.DisplayName, $a.SmtpAddress, $a.Ms)
            $accountCount++
            if ($a.SmtpAddress) { $nonEmpty++ }
        }
        if ($jobError) { Say "  the reader reported: $jobError" }
    }
    elseif (-not $finished) { Say ("  no answer within {0} s and no prompt seen; the child job was stopped (Outlook was not touched)." -f $TimeoutSeconds) }

    $verdict = Get-VerifyVerdict -SessionId $sid -OutlookRunning $true -AttachStartedAnother $another -PromptSeen ($null -ne $prompt) -JobFinished $finished -AccountCount $accountCount -NonEmptySmtpCount $nonEmpty -JobError $jobError
    Say "VERDICT: $verdict"
    if ($verdict -eq $VerdictOk) { exit 0 }
    if ($verdict -eq $VerdictNotHere) { exit 2 }
    exit 1
}

if ($Revert -and -not $Execute) { throw '-Revert only means something with -Execute.' }
if ($Execute -and $Verify) { throw 'Run -Execute and -Verify separately: Outlook has to start between them.' }
if ($Execute) { Invoke-Execute }
if ($Verify) { Invoke-Verify }
Show-Plan
