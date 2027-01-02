# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

<#
.SYNOPSIS
    Sets the registry values that keep Office's first-run dialogs, the new Outlook and AutoArchive away from a test guest, so
    that Outlook starts there without anybody to click.

.DESCRIPTION
    Runs on a test guest before Outlook's first start, as the user who will run Outlook, under Windows PowerShell 5.1.
    -Execute needs an elevated session, because some of the values are policies. It needs OutlookMapiInterop.ps1 and
    ScriptHelpers.ps1 beside it, and refuses any other machine: it turns Office's online services off, which is no advice
    for a PC that somebody uses.

    A dialog on a guest without a person stops the machine: every COM call behind it waits. Importing a profile with a .prf
    keeps only Outlook's own profile wizard away.

    That the privacy values also keep the consent screen "Your privacy matters" away is not documented by Microsoft. And a
    value that is written need not be read. So look once whether a dialog still appears, as the last lines of the output say.

.PARAMETER OfficeVersion
    The version in Office's registry paths. 16.0 is Outlook 2016 to 2024 and Microsoft 365.

.PARAMETER Execute
    Write. Without it, prints what it would set and changes nothing.

.PARAMETER Verify
    Read every value back and report. Writes nothing. -Execute does this too, after writing.

.PARAMETER ExpectedUser
    The users the guest guard accepts (Assert-TestbedGuest in OutlookMapiInterop.ps1).

.PARAMETER Root
    The registry root to write under. Default: this user's own. Another user's, when it is loaded, for a user who may not
    write policies (RehearsalPractice.ps1).

.EXAMPLE
    .\Set-OfficeFirstRunSuppressed.ps1
    .\Set-OfficeFirstRunSuppressed.ps1 -Execute
    .\Set-OfficeFirstRunSuppressed.ps1 -Verify
#>
[CmdletBinding()]
param(
    [string] $OfficeVersion = '16.0',
    [string[]] $ExpectedUser = @('vmadmin'),
    [string] $Root = 'HKCU:',
    [switch] $Execute,
    [switch] $Verify
)

$ErrorActionPreference = 'Stop'

# Before anything is printed or read.
. "$PSScriptRoot\OutlookMapiInterop.ps1"
Assert-TestbedGuest -ExpectedUser $ExpectedUser

. (Join-Path $PSScriptRoot 'ScriptHelpers.ps1')

# Every value this script touches, with its reason.
$settings = @(
    @{ Key = "HKCU:\Software\Microsoft\Office\$OfficeVersion\Common\General"
       Name = 'ShownFirstRunOptin'; Type = 'DWord'; Value = 1
       Why  = 'The classic first-run opt-in marker. Present means "already shown".' }

    @{ Key = "HKCU:\Software\Microsoft\Office\$OfficeVersion\FirstRun"
       Name = 'BootedRTM'; Type = 'DWord'; Value = 1
       Why  = 'Marks the first-run boot as already done.' }

    @{ Key = "HKCU:\Software\Microsoft\Office\$OfficeVersion\FirstRun"
       Name = 'disablemovie'; Type = 'DWord'; Value = 1
       Why  = 'Suppresses the first-run welcome animation.' }

    @{ Key = "HKCU:\Software\Microsoft\Office\$OfficeVersion\Registration"
       Name = 'AcceptAllEulas'; Type = 'DWord'; Value = 1
       Why  = 'Accepts the licence terms so no EULA page appears.' }

    @{ Key = "HKCU:\Software\Microsoft\Office\$OfficeVersion\Common\PromoDialog"
       Name = 'FluentWelcomeDialogShown'; Type = 'DWord'; Value = 1
       Why  = 'The "Check out our new look" theme dialog of the second start counts as shown.' }

    # ---- privacy and connected experiences
    @{ Key = "HKCU:\Software\Policies\Microsoft\office\$OfficeVersion\common\privacy"
       Name = 'disconnectedstate'; Type = 'DWord'; Value = 2
       Why  = 'Connected experiences off. 2 = disconnected. Probably also what keeps the first-run consent page away.' }

    @{ Key = "HKCU:\Software\Policies\Microsoft\office\$OfficeVersion\common\privacy"
       Name = 'usercontentdisabled'; Type = 'DWord'; Value = 2
       Why  = 'Experiences analysing user content off.' }

    @{ Key = "HKCU:\Software\Policies\Microsoft\office\$OfficeVersion\common\privacy"
       Name = 'downloadcontentdisabled'; Type = 'DWord'; Value = 2
       Why  = 'Experiences downloading online content off.' }

    @{ Key = "HKCU:\Software\Policies\Microsoft\office\$OfficeVersion\common\privacy"
       Name = 'controllerconnectedservicesenabled'; Type = 'DWord'; Value = 2
       Why  = 'Optional connected experiences off.' }

    @{ Key = "HKCU:\Software\Policies\Microsoft\office\$OfficeVersion\common\privacy"
       Name = 'sendtelemetry'; Type = 'DWord'; Value = 3
       Why  = 'Diagnostic data level. 3 = neither required nor optional data sent.' }

    # ---- the new Outlook, which has no COM object model: OutlookAI cannot work with it
    @{ Key = "HKCU:\Software\Microsoft\Office\$OfficeVersion\Outlook\Options\General"
       Name = 'HideNewOutlookToggle'; Type = 'DWord'; Value = 1
       Why  = 'Hides the "Try the new Outlook" switch. Documented by Microsoft.' }

    @{ Key = "HKCU:\Software\Microsoft\Office\$OfficeVersion\Outlook\Options\General"
       Name = 'DoNewOutlookAutoMigration'; Type = 'DWord'; Value = 0
       Why  = 'Blocks automatic migration to the new Outlook.' }

    @{ Key = "HKCU:\Software\Microsoft\Office\$OfficeVersion\Outlook\Preferences"
       Name = 'UseNewOutlook'; Type = 'DWord'; Value = 0
       Why  = 'Keeps classic Outlook as the client. The new one has no COM object model, so this is load-bearing, not cosmetic.' }

    @{ Key = "HKCU:\Software\Policies\Microsoft\office\$OfficeVersion\outlook\preferences"
       Name = 'NewOutlookMigrationUserSetting'; Type = 'DWord'; Value = 0
       Why  = 'Policy form of the same block. Documented by Microsoft.' }

    # ---- AutoArchive moves mail out of a store by itself, which the live tests' count of every folder takes for lost mail
    @{ Key = "HKCU:\Software\Policies\Microsoft\office\$OfficeVersion\outlook\preferences"
       Name = 'DoAging'; Type = 'DWord'; Value = 0
       Why  = 'AutoArchive off, for every profile: Office''s own policy "Turn on AutoArchive".' }
)

foreach ($s in $settings) { $s.Key = $s.Key.Replace('HKCU:', $Root) }

if (-not ($Execute -or $Verify)) {
    Say 'DRY RUN. Would set:'
    foreach ($s in $settings) { "    {0}\{1} = {2}   # {3}" -f $s.Key, $s.Name, $s.Value, $s.Why }
    Say 'Re-run with -Execute to write, or -Verify to read back.'
    return
}

if ($Execute) {
    Say '== Execute =='
    foreach ($s in $settings) {
        if (-not (Test-Path $s.Key)) { New-Item -Path $s.Key -Force | Out-Null; Say "  created $($s.Key)" }
        New-ItemProperty -Path $s.Key -Name $s.Name -PropertyType $s.Type -Value $s.Value -Force | Out-Null
        Say "  set $($s.Name) = $($s.Value)"
    }
}

Say '== Verify =='
$bad = 0
foreach ($s in $settings) {
    $actual = $null
    if (Test-Path $s.Key) {
        $p = Get-ItemProperty -Path $s.Key -ErrorAction SilentlyContinue
        if ($p) { $actual = $p.($s.Name) }
    }
    if ($actual -eq $s.Value) { Say ("  OK   {0} = {1}" -f $s.Name, $actual) }
    else { $bad++; Say ("  FAIL {0} = {1}, wanted {2}" -f $s.Name, $actual, $s.Value) }
}

Say ''
if ($bad -eq 0) {
    Say 'Every value is set.'
} else {
    Say "$bad value(s) are not set."
}

# The values prove only that something was written. Whether a dialog still appears shows when Outlook starts.
Say ''
Say 'REGISTRY VALUES ARE NOT THE ANSWER. Start Outlook and confirm no dialog appears:'
Say '    $p = Start-Process OUTLOOK.EXE -PassThru; Start-Sleep 60'
Say '    Get-Process | Where-Object { $_.MainWindowHandle -ne 0 } | Select ProcessName, MainWindowTitle'
Say 'A window titled anything other than an Outlook folder view is a dialog, and a dialog on an'
Say 'unattended guest is a hang rather than a prompt.'

if ($bad -gt 0) { exit 1 }
exit 0
