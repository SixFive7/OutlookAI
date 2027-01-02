# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    Signs the Exchange VM's Outlook in to a Microsoft 365 mailbox: the first account of a new profile, a
    second account in that profile, or an account whose sign-in has lapsed. It also signs the test account in
    to Outlook on the web, and checks before a live run that both accounts are signed in.

.DESCRIPTION
    Run it on the host, as the Windows user who stored the credential (DPAPI, CurrentUser), with a lease on the
    VM (Testbed/host/Set-TestbedLease.ps1).

    THE NETWORK FIRST. Every mode asks whether the guest reaches the two Microsoft 365 servers that a sign-in
    and a mailbox need. When it does not, the script restarts the guest's network adapter once, and when that
    does not help the run ends and says so. Hyper-V's Default Switch takes another range of addresses when the
    host restarts, and a VM that was saved across it wakes with an address that leads nowhere. Both accounts
    then stand disconnected (ExchangeConnectionMode 400) without a sign-in page, which looks like a lapsed
    sign-in and is none. Asking for a new address (ipconfig /renew) gets no answer then; the restarted adapter
    has one in seconds.

    THE STEPS, each a call of Testbed/guest/Connect-ExchangeAccount.ps1 on the guest in session 1 at -RunLevel
    Limited, the level of the Outlook it drives:

      -Mode NewProfile (Outlook's first start, with no profile yet):
        1. Address   the guest puts the focus on the "Email Account Setup" box; the host types the address and Enter.
        2. Password  the guest holds the focus on the password field of Microsoft's page; the host types the
                     password and Enter. When Outlook's own dialog says first that the account is added, because
                     Windows still holds its sign-in, steps 2 to 4 are skipped.
        3. Code      only when the sign-in asks for one: the host makes a code that is good for at least 12 s
                     more and types it.
        4. Choose "No, this app only" when Windows offers to sign in to all apps and to register the device.
           Never "Yes": that adds a device to the tenant.
        5. Clear Outlook's "Set up Outlook Mobile on my phone, too", then "Done".
        6. Verify    over COM: an Exchange account with this address, cached.
      -Mode AddAccount -Account <address> (a second mailbox in the existing profile): the running Outlook opens
        its own "Add Account" dialog, and steps 1 to 5 follow. When Outlook says that it has to be restarted,
        step 6 is left to -Mode Preflight after that restart.
      -Mode Reauth (a profile whose sign-in has lapsed): the same from step 2, for the page Outlook has raised.

    WHEN ONLY A PERSON CAN GO ON. After the password the script reads which page Microsoft shows. It answers a
    page that asks for a code only when the account's credential file holds a secret for codes. Every other
    page for a second factor - "More information required", "Approve sign in request", "Verify your identity" -
    ends the run with exit 5 and prints the page's words. It clicks and skips nothing there, "Skip for now"
    included.

    THE SECRETS. Testbed/host/Get-ExchangeCredential.ps1 decrypts them in memory at the moment each is typed.
    They reach the guest as keystrokes alone: not in a script block, not as an argument, not in a file, and
    nothing prints or logs them. Hyper-V's Msvm_Keyboard.TypeText gives the keys to whatever has the focus on
    the guest's screen. So nothing is typed until the guest reports READY, with the focus on the right field of
    the right window and held there; LOST-FOCUS, NOT-FOUND and TIMEOUT end the run with nothing typed.
    What the script prints names an account by its role and never by its address, because one of them is real
    and a live run keeps these lines in its logs.

    ONE PowerShell Direct SESSION. A second connection that is opened while another is being set up fails with
    "The credential is invalid", and each of those counts as a failed logon on the guest, which locks the
    account after 10 in 10 minutes. So every call goes through one session, one after another, and the step
    that stays alive while the host types runs as a background job on the guest.

    EXIT CODES: 0 signed in (Preflight: everything holds); 1 failed; 4 refused; 5 stopped for a person, because
    Microsoft asked for a second factor that only the owner of the account can give.

.PARAMETER VMName
    Must be the VM that the exchangeVm block of Testbed/testbed.json names. Any other is refused, because the
    script types a mailbox's password into it.

.PARAMETER Account
    The mailbox to sign in: the role that testbed.json's exchangeVm.accounts gives it, hub or bystander, or its
    address. Any other is refused. testbed.json holds no address; each is the "account" field of the account's
    own gitignored credential file. AddAccount, OwaSignIn and OwaSignOut need it. Without it Preflight checks
    every account, and the other modes take the first one, the bystander.

.PARAMETER Mode
    NewProfile, AddAccount and Reauth: see the steps above.

    Preflight types nothing and comes before every live run. First it brings Defender's signatures up to date
    and waits until Security Center says so: while they are old, Outlook's Object Model Guard asks Allow or
    Deny for every address that another process reads, and a run hangs on that. Then it reads whether each
    account is still signed in. Exit 0 when both hold. When an account is not signed in, run -Mode Reauth,
    unless it says OLD-OST: Outlook has refused the account's .ost file as an old copy of the mailbox (Office's
    alert, OAlerts event 300) and holds the account disconnected. That is no lapsed sign-in, Outlook shows no
    sign-in page for it, and Reauth cannot help. Put the .ost files aside: the live runner does that with
    -Checkpoint, and by hand it is guest/Reset-OutlookOfflineStore.ps1. It happens when the VM goes back to a
    checkpoint outside the runner and keeps its .ost files.

    OwaSignIn opens Outlook on the web in an InPrivate Edge window on the guest, types the address, the
    password and a code when one is asked for, answers "Stay signed in?" with No, and waits for the mail page.
    OwaSignOut signs out there and closes every InPrivate window. Both take the test account alone, the one
    with the role "hub", and never the VM's real mailbox. Whoever ran them puts the VM back to its checkpoint
    afterwards (AGENTS.md), and its .ost files aside.

.PARAMETER DefenderOnly
    With -Mode Preflight: bring Defender's signatures up to date and stop there. For the moment before Outlook
    starts: an Outlook that was started on old signatures still asks, although they are new a minute later.

.PARAMETER StartOutlook
    With -Mode NewProfile: start Outlook in session 1, not elevated, before step 1.

.PARAMETER RepoRoot
    The main checkout, where the gitignored credential files of the guest and of the accounts are. Defaults to
    two levels above this script.

.PARAMETER PageWaitSeconds
    How long a step waits for the page or the dialog it needs. Default 90.

.PARAMETER SelfTest
    Tests reading a step's status file, the decisions taken from it, and the checks of the VM's name and the
    account. No VM, no credential.
#>
[CmdletBinding(DefaultParameterSetName = 'Run')]
param(
    [Parameter(Mandatory = $true, ParameterSetName = 'Run')] [string] $VMName,
    [Parameter(ParameterSetName = 'Run')] [ValidateSet('NewProfile', 'AddAccount', 'Reauth', 'Preflight', 'OwaSignIn', 'OwaSignOut')] [string] $Mode = 'NewProfile',
    [Parameter(ParameterSetName = 'Run')] [string] $Account,
    [Parameter(ParameterSetName = 'Run')] [switch] $StartOutlook,
    [Parameter(ParameterSetName = 'Run')] [switch] $DefenderOnly,
    [Parameter(ParameterSetName = 'Run')] [string] $RepoRoot,
    [Parameter(ParameterSetName = 'Run')] [int] $PageWaitSeconds = 90,
    [Parameter(Mandatory = $true, ParameterSetName = 'SelfTest')] [switch] $SelfTest
)
if (-not $PSBoundParameters.ContainsKey('RepoRoot')) { $RepoRoot = (Split-Path -Parent (Split-Path -Parent $PSScriptRoot)) }
$ErrorActionPreference = 'Stop'

# =============================================================================================
# Pure decisions
# =============================================================================================

# A status file as Connect-ExchangeAccount.ps1 writes it: 'STATE <word>', 'AT <time>', detail lines.
function ConvertFrom-StepStatus {
    param([string[]] $Lines)
    $all = @($Lines | Where-Object { $null -ne $_ })
    if ($all.Count -eq 0 -or $all[0] -notmatch '^STATE (\S+)$') {
        return [pscustomobject]@{ State = 'NONE'; Detail = @() }
    }
    $state = $Matches[1]
    $detail = @()
    if ($all.Count -gt 2) { $detail = @($all[2..($all.Count - 1)]) }
    return [pscustomobject]@{ State = $state; Detail = $detail }
}

# Whether the host may type now: only on READY, and only when the guest says the focus is where this step
# needs it - a password field for the password, any other field for the rest.
function Test-MayType {
    param($Status, [string] $Step)
    if ($null -eq $Status -or $Status.State -ne 'READY') { return $false }
    $focus = @($Status.Detail | Where-Object { $_ -like 'FOCUS *' })
    if ($focus.Count -ne 1) { return $false }
    if ($Step -eq 'Password') { return ($focus[0].Contains(' password=True ')) }
    return ($focus[0].Contains(' password=False '))
}

# The VM this may type into: exactly the one testbed.json's exchangeVm names.
function Get-ExchangeVmProblem {
    param([string] $VMName, $Testbed)
    $record = $null
    if ($null -ne $Testbed -and $Testbed.PSObject.Properties.Name -contains 'exchangeVm') { $record = $Testbed.exchangeVm }
    if ($null -eq $record -or -not ($record.vmName -is [string]) -or -not $record.vmName) {
        return 'REFUSING: Testbed/testbed.json records no exchangeVm, so no VM is the Exchange test VM.'
    }
    if ($VMName -cne $record.vmName) {
        return "REFUSING: '$VMName' is not the Exchange test VM ('$($record.vmName)' in Testbed/testbed.json). This script types a mailbox password into the VM it is given."
    }
    return $null
}

# The accounts this may type a password for: exactly those in testbed.json's exchangeVm.accounts, in its
# order; the first is the default. That record gives each a role and a credential file, and no address:
# the address is the file's "account" field, which $AddressOf reads at run time.
function Get-ExchangeAccounts {
    param($Testbed, [scriptblock] $AddressOf)
    if ($null -eq $Testbed -or -not ($Testbed.PSObject.Properties.Name -contains 'exchangeVm')) { return @() }
    $vm = $Testbed.exchangeVm
    if ($null -eq $vm -or -not ($vm.PSObject.Properties.Name -contains 'accounts')) { return @() }
    $list = New-Object System.Collections.Generic.List[object]
    foreach ($a in @($vm.accounts)) {
        if ($null -eq $a -or -not ($a.credentialFile -is [string]) -or -not $a.credentialFile) { continue }
        $address = [string](& $AddressOf ([string]$a.credentialFile))
        $list.Add([pscustomobject]@{ Role = [string]$a.role; CredentialFile = [string]$a.credentialFile; Address = $address })
    }
    return $list.ToArray()
}
# -Account as a role or an address, whatever its case. Returns the address as its credential file spells it,
# and its role - or the refusal, which names roles and never the address of a recorded account.
function Resolve-ExchangeAccount {
    param([string] $Account, [object[]] $Known)
    $Known = @($Known | Where-Object { $null -ne $_ })
    if ($Known.Count -eq 0) { return [pscustomobject]@{ Account = $null; Role = $null; Problem = 'REFUSING: Testbed/testbed.json records no exchangeVm.accounts, so no mailbox is this VM''s to sign in.' } }
    if ([string]::IsNullOrWhiteSpace($Account)) { return [pscustomobject]@{ Account = $Known[0].Address; Role = $Known[0].Role; Problem = $null } }
    $given = $Account.Trim()
    foreach ($k in $Known) {
        if ([string]::Equals([string]$k.Role, $given, [StringComparison]::OrdinalIgnoreCase) -or [string]::Equals([string]$k.Address, $given, [StringComparison]::OrdinalIgnoreCase)) {
            return [pscustomobject]@{ Account = $k.Address; Role = $k.Role; Problem = $null }
        }
    }
    return [pscustomobject]@{ Account = $null; Role = $null; Problem = "REFUSING: '$Account' is neither the role nor the address of an account testbed.json's exchangeVm.accounts records (roles: $(@($Known | ForEach-Object { $_.Role }) -join ', ')). This script types a mailbox password; it types one only for a mailbox the record names." }
}

# Outlook on the web signs in the test account only: the one testbed.json records as the hub.
function Get-OwaAccountProblem {
    param([string] $Account, $Resolved)
    if ([string]::IsNullOrWhiteSpace($Account)) { return 'REFUSING: Outlook on the web needs -Account hub (or the test account''s address), and only the test account may be given.' }
    if ($null -ne $Resolved -and $null -eq $Resolved.Problem -and ([string]$Resolved.Role) -ceq 'hub') { return $null }
    return "REFUSING: Outlook on the web signs in the test account only; '$Account' is not the account testbed.json records as the hub."
}

# What a -Step Page status says: the page kind and its texts.
function Get-PageKind {
    param($Status)
    if ($null -eq $Status -or $Status.State -ne 'DONE') { return 'UNREAD' }
    $line = @($Status.Detail | Where-Object { $_ -like 'PAGE *' } | Select-Object -First 1)
    if ($line.Count -eq 0) { return 'UNREAD' }
    return ($line[0].Substring(5)).Trim()
}

# What step 3 does with the page it read: TYPE a code, CONTINUE, STOP-MAINTAINER (exit 5) or FAIL.
function Get-AfterPasswordAction {
    param([string] $Kind, [bool] $HasTotp)
    switch ($Kind) {
        'CODE' { if ($HasTotp) { return 'TYPE' } else { return 'STOP-MAINTAINER' } }
        'MFA' { return 'STOP-MAINTAINER' }
        'PASSWORD' { return 'FAIL' }
        'ERROR' { return 'FAIL' }
        default { return 'CONTINUE' }
    }
}

# What the run does with the page that follows the address: PASSWORD, type it; ADDED, Outlook has the account
# already, without a sign-in page; STOP-MAINTAINER (exit 5); FAIL; or WAIT, read the page again.
function Get-AfterAddressAction {
    param([string] $Kind)
    switch ($Kind) {
        'PASSWORD' { return 'PASSWORD' }
        'SETUP-ADDED' { return 'ADDED' }
        'MFA' { return 'STOP-MAINTAINER' }
        'SETUP-FAILED' { return 'FAIL' }
        'ERROR' { return 'FAIL' }
        default { return 'WAIT' }
    }
}

# The accounts a preflight asks about: all of them, or the one -Account named.
function Get-PreflightAccounts {
    param([object[]] $Known, [bool] $OneNamed, [string] $Address)
    if (-not $OneNamed) { return @($Known) }
    return @($Known | Where-Object { [string]::Equals([string]$_.Address, $Address, [StringComparison]::OrdinalIgnoreCase) })
}

# Whether an Office alert is the one Outlook raises when it refuses a data file as older than the mailbox on the
# server (OAlerts event 300, Office LTSC 2024). In English only: a translated alert does not match, and then the
# advice is the one for a lapsed sign-in.
function Test-OldCopyAlert {
    param([string] $Text)
    return ([string]$Text) -match '(?i)\bold copy of your Outlook data file\b'
}

# What the guest says of its network ($NetworkLook, below): '' when it reached every server, or else which ones it
# did not reach, and its own address. A guest that says nothing has no network either.
function Get-NetworkProblem {
    param([object] $Look)
    if ($null -eq $Look -or @($Look.Servers).Count -eq 0) { return 'the guest did not say what it reaches' }
    $missed = @(@($Look.Servers) | Where-Object { -not $_.Reached } | ForEach-Object { [string]$_.Name })
    if ($missed.Count -eq 0) { return '' }
    $address = [string]$Look.Address
    if (-not $address) { $address = 'none' }
    return "the guest does not reach $($missed -join ' or ') (its own address: $address)"
}

# The ExchangeConnectionMode in a Verify status - 'account <a>: type 0, ExchangeConnectionMode 400, ...' - or
# $null when it names none.
function Get-VerifyConnectionMode {
    param([string[]] $Detail)
    foreach ($line in @($Detail)) {
        $m = [regex]::Match([string]$line, 'ExchangeConnectionMode (\d+)')
        if ($m.Success) { return [int]$m.Groups[1].Value }
    }
    return $null
}

# What preflight 2 says of an account that is not signed in. OLD-OST when Outlook holds it disconnected
# (ExchangeConnectionMode 400) and an old-copy alert came since this Outlook started: Outlook raises no sign-in page
# for that, so -Mode Reauth cannot help. Otherwise the advice to sign in. It names the alert's time, never its text.
function Get-NotSignedInAdvice {
    param([string] $Role, [string[]] $Detail, [object[]] $Alerts, [string] $Checkpoint)
    $old = @(@($Alerts) | Where-Object { $null -ne $_ -and (Test-OldCopyAlert ([string]$_.Text)) })
    if ((Get-VerifyConnectionMode $Detail) -eq 400 -and $old.Count -gt 0) {
        if (-not $Checkpoint) { $Checkpoint = '<its newest checkpoint>' }
        return "OLD-OST: Outlook refused a data file (.ost) as an old copy of its mailbox at $($old[0].Utc) " `
            + "(OAlerts event 300, since this Outlook started), and holds the $Role disconnected (ExchangeConnectionMode 400). " `
            + 'No sign-in has lapsed, and -Mode Reauth cannot fix it: Outlook raises no sign-in for it. ' `
            + "Run the live tier with -Checkpoint $Checkpoint (Testbed/host/Invoke-LiveTierOnGuest.ps1), which sets both .ost files " `
            + 'aside before Outlook starts, or set them aside with guest/Reset-OutlookOfflineStore.ps1 -Execute -ResetSearchIndex ' `
            + 'once host/Restart-Guest.ps1 has quit Outlook.'
    }
    return "not signed in - run this script with -Mode Reauth -Account $Role"
}

# What a step that only reads or clicks runs on the guest: Connect-ExchangeAccount.ps1 as a task in session 1,
# and then its status file. The file a step of the same name left is removed first, so that a task that never
# started leaves no status, and not the answer about another account.
$GuestStepCall = {
    param([string] $Arguments, [int] $Timeout, [string] $Folder)
    Set-ExecutionPolicy -Scope Process Bypass -Force
    Set-Location -LiteralPath $Folder
    $status = "$Folder\exchange\signin\$(($Arguments -split ' ')[1]).status.txt"
    Remove-Item -LiteralPath $status -Force -ErrorAction SilentlyContinue
    # ps51-native-stderr-ok: a PowerShell script on the guest, not a program, run inside an Invoke-Command block where the host's 'Stop' does not apply - the remote session's default is 'Continue'
    & .\Register-InteractiveTask.ps1 -RunLevel Limited -TimeoutSeconds $Timeout -Script "& '$Folder\Connect-ExchangeAccount.ps1' $Arguments" *>&1 | Out-Null
    Get-Content -LiteralPath $status -ErrorAction SilentlyContinue
}

# A line with every account's address replaced by its role: one of the two mailboxes is a real one, and the
# guest's own words - a status, a page, an alert - carry the address too.
function Hide-AccountAddress {
    param([string] $Text, [object[]] $Known)
    foreach ($k in @($Known | Where-Object { $null -ne $_ -and $_.Address })) {
        $Text = [regex]::Replace($Text, [regex]::Escape([string]$k.Address), "<$($k.Role)>", 'IgnoreCase')
    }
    return $Text
}

# Say, the assertions of the self-test and the other helpers the scripts share.
. (Join-Path $PSScriptRoot '..\guest\ScriptHelpers.ps1')
# Opens the session to the guest, and opens it again when that fails.
. (Join-Path $PSScriptRoot 'TestbedPool.ps1')

if ($SelfTest) {
    Write-Host "Invoke-ExchangeSignIn.ps1 -SelfTest under PowerShell $($PSVersionTable.PSVersion). No VM, no credential."
    Start-SelfTest
    $ready = ConvertFrom-StepStatus @('STATE READY', 'AT 2026-10-03T19:54:03', 'window "" (explorer) handle=1', 'FOCUS Edit aid="i0118" class="" password=True process=Microsoft.AAD.BrokerPlugin topHandle=1 foreground=1')
    Assert-SelfTestEqual 'a status file is read' 'READY' $ready.State
    Assert-SelfTestEqual 'its detail lines are kept' 2 $ready.Detail.Count
    Assert-SelfTestEqual 'a password page held on a password field may be typed into' $true (Test-MayType $ready 'Password')
    Assert-SelfTestEqual 'but not as a code page' $false (Test-MayType $ready 'Code')
    $plain = ConvertFrom-StepStatus @('STATE READY', 'AT x', 'window "Email Account Setup" (OUTLOOK) handle=2', 'FOCUS Pane aid="1" class="RICHEDIT60W" password=False process=OUTLOOK topHandle=2 foreground=2')
    Assert-SelfTestEqual 'an address box may take the address' $true (Test-MayType $plain 'Address')
    Assert-SelfTestEqual 'and never the password' $false (Test-MayType $plain 'Password')
    Assert-SelfTestEqual 'LOST-FOCUS types nothing' $false (Test-MayType (ConvertFrom-StepStatus @('STATE LOST-FOCUS', 'AT x', 'FOCUS Edit aid="i0118" class="" password=True')) 'Password')
    Assert-SelfTestEqual 'NOT-FOUND types nothing' $false (Test-MayType (ConvertFrom-StepStatus @('STATE NOT-FOUND', 'AT x')) 'Code')
    Assert-SelfTestEqual 'a READY with no focus line types nothing' $false (Test-MayType (ConvertFrom-StepStatus @('STATE READY', 'AT x')) 'Address')
    Assert-SelfTestEqual 'an empty file is no state' 'NONE' (ConvertFrom-StepStatus @()).State
    Assert-SelfTestEqual 'a garbled first line is no state' 'NONE' (ConvertFrom-StepStatus @('READY')).State
    $record = [pscustomobject]@{ exchangeVm = [pscustomobject]@{ vmName = 'OutlookAI-Exchange' } }
    Assert-SelfTestEqual 'the recorded VM is accepted' '' ([string](Get-ExchangeVmProblem 'OutlookAI-Exchange' $record))
    Assert-SelfTestEqual 'another VM is refused' $true ((Get-ExchangeVmProblem 'OutlookAI-Indexed' $record) -like 'REFUSING*')
    Assert-SelfTestEqual 'a case variant is refused' $true ((Get-ExchangeVmProblem 'outlookai-exchange' $record) -like 'REFUSING*')
    Assert-SelfTestEqual 'no record refuses' $true ((Get-ExchangeVmProblem 'OutlookAI-Exchange' ([pscustomobject]@{ vmName = 'x' })) -like 'REFUSING*')
    $real = Get-Content -LiteralPath (Join-Path (Split-Path -Parent $PSScriptRoot) 'testbed.json') -Raw | ConvertFrom-Json
    Assert-SelfTestEqual 'and testbed.json records the Exchange VM this script is for' '' ([string](Get-ExchangeVmProblem 'OutlookAI-Exchange' $real))
    $fakeAddressOf = { param([string] $File) switch ($File) { 'exchange-credentials.json' { 'first@example.invalid' } 'exchange-credentials-two.json' { 'Second@example.invalid' } default { throw "no $File" } } }
    $two = [pscustomobject]@{ exchangeVm = [pscustomobject]@{ vmName = 'OutlookAI-Exchange'; accounts = @(
                [pscustomobject]@{ address = 'bystander@exchange-vm.invalid'; credentialFile = 'exchange-credentials.json'; role = 'bystander' },
                [pscustomobject]@{ address = 'hub@exchange-vm.invalid'; credentialFile = 'exchange-credentials-two.json'; role = 'hub' }) } }
    $known = @(Get-ExchangeAccounts $two $fakeAddressOf)
    Assert-SelfTestEqual 'each account''s address is read from its own credential file' 'first@example.invalid|Second@example.invalid' (@($known | ForEach-Object { $_.Address }) -join '|')
    Assert-SelfTestEqual 'no -Account means the first recorded account' 'first@example.invalid' (Resolve-ExchangeAccount '' $known).Account
    Assert-SelfTestEqual 'a recorded account is accepted by address, in its file''s spelling' 'Second@example.invalid' (Resolve-ExchangeAccount 'second@EXAMPLE.invalid' $known).Account
    Assert-SelfTestEqual 'and by its role' 'Second@example.invalid|hub' ((Resolve-ExchangeAccount 'HUB' $known) | ForEach-Object { "$($_.Account)|$($_.Role)" })
    Assert-SelfTestEqual 'an unrecorded account is refused' $true ((Resolve-ExchangeAccount 'third@example.invalid' $known).Problem -like 'REFUSING*')
    Assert-SelfTestEqual 'and the refusal lists roles, never a recorded address' $false ((Resolve-ExchangeAccount 'third@example.invalid' $known).Problem -like '*first@*')
    Assert-SelfTestEqual 'no accounts on record refuses' $true ((Resolve-ExchangeAccount 'first@example.invalid' @(Get-ExchangeAccounts $record $fakeAddressOf)).Problem -like 'REFUSING*')
    $realAccounts = @($real.exchangeVm.accounts)
    Assert-SelfTestEqual 'testbed.json records the bystander first and the hub' 'bystander|hub' (@($realAccounts | ForEach-Object { [string]$_.role }) -join '|')
    Assert-SelfTestEqual 'and names each by a placeholder, never by an address' 'bystander@exchange-vm.invalid|hub@exchange-vm.invalid' (@($realAccounts | ForEach-Object { [string]$_.address }) -join '|')
    Assert-SelfTestEqual 'each with a credential file -AddressOf will read' 2 @($realAccounts | Where-Object { [string]$_.credentialFile -cmatch '^exchange-credentials(-[A-Za-z0-9-]+)?\.json$' }).Count
    Assert-SelfTestEqual 'a page status is read' 'MFA' (Get-PageKind (ConvertFrom-StepStatus @('STATE DONE', 'AT x', 'PAGE MFA', 'window "x"', 'TEXT More information required')))
    Assert-SelfTestEqual 'an unread page' 'UNREAD' (Get-PageKind (ConvertFrom-StepStatus @('STATE TIMEOUT', 'AT x')))
    Assert-SelfTestEqual 'an MFA page stops for the maintainer' 'STOP-MAINTAINER' (Get-AfterPasswordAction 'MFA' $true)
    Assert-SelfTestEqual 'a code page with a TOTP secret is typed' 'TYPE' (Get-AfterPasswordAction 'CODE' $true)
    Assert-SelfTestEqual 'a code page without one stops for the maintainer' 'STOP-MAINTAINER' (Get-AfterPasswordAction 'CODE' $false)
    Assert-SelfTestEqual 'the password page again fails' 'FAIL' (Get-AfterPasswordAction 'PASSWORD' $false)
    Assert-SelfTestEqual 'an error page fails' 'FAIL' (Get-AfterPasswordAction 'ERROR' $true)
    Assert-SelfTestEqual 'the device offer continues' 'CONTINUE' (Get-AfterPasswordAction 'DEVICE' $false)
    Assert-SelfTestEqual 'no page continues' 'CONTINUE' (Get-AfterPasswordAction 'NONE' $false)
    Assert-SelfTestEqual 'after the address, a password page is typed into' 'PASSWORD' (Get-AfterAddressAction 'PASSWORD')
    Assert-SelfTestEqual 'and an account added without one is taken as it is' 'ADDED' (Get-AfterAddressAction 'SETUP-ADDED')
    Assert-SelfTestEqual 'a second factor there stops for the maintainer' 'STOP-MAINTAINER' (Get-AfterAddressAction 'MFA')
    Assert-SelfTestEqual 'and Outlook''s own failure, or an error page, fails' @('FAIL', 'FAIL') @((Get-AfterAddressAction 'SETUP-FAILED'), (Get-AfterAddressAction 'ERROR'))
    Assert-SelfTestEqual 'anything else is read again' @('WAIT', 'WAIT', 'WAIT', 'WAIT') @((Get-AfterAddressAction 'NONE'), (Get-AfterAddressAction 'SETUP-START'), (Get-AfterAddressAction 'SETUP-BUSY'), (Get-AfterAddressAction 'UNREAD'))
    Assert-SelfTestEqual 'a preflight asks about every account' 'bystander|hub' (@(Get-PreflightAccounts $known $false $known[0].Address | ForEach-Object { $_.Role }) -join '|')
    Assert-SelfTestEqual 'and given one, about that one alone' 'hub' (@(Get-PreflightAccounts $known $true 'SECOND@example.invalid' | ForEach-Object { $_.Role }) -join '|')
    Assert-SelfTestEqual 'Outlook on the web signs in the hub' $true ($null -eq (Get-OwaAccountProblem 'hub' (Resolve-ExchangeAccount 'hub' $known)))
    Assert-SelfTestEqual 'given by its address too' $true ($null -eq (Get-OwaAccountProblem 'second@example.invalid' (Resolve-ExchangeAccount 'second@example.invalid' $known)))
    Assert-SelfTestEqual 'and never the bystander' $true ([string](Get-OwaAccountProblem 'first@example.invalid' (Resolve-ExchangeAccount 'first@example.invalid' $known))).StartsWith('REFUSING')
    Assert-SelfTestEqual 'nor by its role' $true ([string](Get-OwaAccountProblem 'bystander' (Resolve-ExchangeAccount 'bystander' $known))).StartsWith('REFUSING')
    Assert-SelfTestEqual 'nor an account given by nobody' $true ([string](Get-OwaAccountProblem '' (Resolve-ExchangeAccount '' $known))).StartsWith('REFUSING')
    # Two alerts of Office LTSC 2024 at Outlook's start, word for word.
    $oldCopy = [pscustomobject]@{ Utc = '2026-11-18T07:41:14Z'; Text = 'Microsoft Outlook Outlook is using an old copy of your Outlook data file (.ost). Exit Outlook, delete the file, and restart Outlook. A new file will be automatically created the next time you initiate a send/receive. P1: 301737 P2: 16.0.17932.21000 P3: 4q0i4P4:' }
    $compositor = [pscustomobject]@{ Utc = '2026-11-18T07:41:08Z'; Text = 'Compositor Type: 1OUTLOOKP1: %3P2: %4P3: %5P4: %6' }
    Assert-SelfTestEqual 'the old-copy alert is told by its words' $true (Test-OldCopyAlert $oldCopy.Text)
    Assert-SelfTestEqual 'and another alert is not' $false (Test-OldCopyAlert $compositor.Text)
    $disconnected = @('account bystander@example.invalid: type 0, ExchangeConnectionMode 400, delivery store "bystander@example.invalid" cached=True, profile "Outlook"')
    Assert-SelfTestEqual 'a Verify status names its connection mode' 400 (Get-VerifyConnectionMode $disconnected)
    Assert-SelfTestEqual 'and one that names none, nothing' $true ($null -eq (Get-VerifyConnectionMode @('no Outlook to attach to')))
    $advice = Get-NotSignedInAdvice 'bystander' $disconnected @($compositor, $oldCopy) 'CP-10-SDK11'
    Assert-SelfTestEqual 'disconnected after an old-copy alert is OLD-OST, at the alert''s time' $true ($advice.StartsWith('OLD-OST: ') -and $advice.Contains(' at 2026-11-18T07:41:14Z '))
    Assert-SelfTestEqual 'and names the set-aside, not Reauth' $true ($advice.Contains('-Checkpoint CP-10-SDK11') -and $advice.Contains('Reset-OutlookOfflineStore.ps1') -and -not $advice.Contains('run this script with -Mode Reauth'))
    Assert-SelfTestEqual 'and no address' $false ($advice.Contains('@'))
    Assert-SelfTestEqual 'disconnected with no such alert is the sign-in''s' 'not signed in - run this script with -Mode Reauth -Account bystander' (Get-NotSignedInAdvice 'bystander' $disconnected @($compositor) 'CP-10-SDK11')
    Assert-SelfTestEqual 'an old-copy alert with the account in another mode is the sign-in''s' $true ((Get-NotSignedInAdvice 'hub' @('account hub@example.invalid: type 0, ExchangeConnectionMode 300') @($oldCopy) 'CP-10-SDK11').StartsWith('not signed in'))
    Assert-SelfTestEqual 'and an account Outlook could not be asked about too' $true ((Get-NotSignedInAdvice 'hub' @('no Outlook to attach to') @($oldCopy) '').StartsWith('not signed in'))
    # An Outlook that is not yet in the Running Object Table still answers through its class factory, and the shared
    # Connect-RunningOutlook asks both. A step that asked the table alone would find no Outlook while one runs.
    $connectText = [System.IO.File]::ReadAllText((Join-Path $PSScriptRoot '..\guest\Connect-ExchangeAccount.ps1'))
    $verifyAt = $connectText.IndexOf("if (`$Step -eq 'Verify') {")
    $verifyEnd = $connectText.IndexOf("if (`$Step -eq 'Choose') {")
    $verifyText = if ($verifyAt -ge 0 -and $verifyEnd -gt $verifyAt) { $connectText.Substring($verifyAt, $verifyEnd - $verifyAt) } else { '' }
    Assert-SelfTestEqual 'the guest''s Verify step attaches through the shared Connect-RunningOutlook, and never asks the Running Object Table alone' @($true, $false, $true) @($verifyText.Contains('$attach = Connect-RunningOutlook'), $verifyText.Contains('GetActiveObject'), $connectText.Contains(". (Join-Path `$PSScriptRoot 'ScriptHelpers.ps1')"))
    # The OpenAddAccount step attaches twice: itself, and in the hidden process that opens the modal dialog, which gets
    # the shared function as text.
    $addAt = $connectText.IndexOf("if (`$Step -eq 'OpenAddAccount') {")
    $addEnd = $connectText.IndexOf("if (`$Step -eq 'Page') {")
    $addText = if ($addAt -ge 0 -and $addEnd -gt $addAt) { $connectText.Substring($addAt, $addEnd - $addAt) } else { '' }
    $addAttaches = [regex]::Matches($addText, [regex]::Escape('$attach = Connect-RunningOutlook')).Count
    Assert-SelfTestEqual 'the guest''s OpenAddAccount step attaches through the shared Connect-RunningOutlook, in its process and in its helper''s, and never asks the Running Object Table alone' @(2, $true, $false) @($addAttaches, $addText.Contains('$helper = (Get-RunningOutlookAttachText) + '), $addText.Contains('GetActiveObject'))
    Assert-SelfTestEqual 'what the guest says of an account shows its role and never its address' 'account <hub>: store "<hub>", beside <bystander>' (Hide-AccountAddress 'account second@example.invalid: store "Second@example.invalid", beside first@example.invalid' $known)
    # The guest's call of a step, here against a folder with a task runner that starts nothing and one that answers.
    $stepFolder = Join-Path ([System.IO.Path]::GetTempPath()) ('exchange-sign-in-' + [guid]::NewGuid().ToString('N'))
    $here = Get-Location
    try {
        [void](New-Item -ItemType Directory -Path "$stepFolder\exchange\signin")
        $statusFile = "$stepFolder\exchange\signin\Verify.status.txt"
        [System.IO.File]::WriteAllText($statusFile, "STATE SIGNED-IN`r`nAT x`r`n")
        [System.IO.File]::WriteAllText("$stepFolder\Register-InteractiveTask.ps1", "'started nothing'")
        Assert-SelfTestEqual 'a step whose task never started has no status, not the one a step before it left' 'NONE' (ConvertFrom-StepStatus @(& $GuestStepCall '-Step Verify -Account x' 5 $stepFolder)).State
        [System.IO.File]::WriteAllText("$stepFolder\Register-InteractiveTask.ps1", "[System.IO.File]::WriteAllText('$statusFile', `"STATE NOT-SIGNED-IN``r``nAT x``r``n`")")
        Assert-SelfTestEqual 'and one that ran has its own' 'NOT-SIGNED-IN' (ConvertFrom-StepStatus @(& $GuestStepCall '-Step Verify -Account x' 5 $stepFolder)).State
    }
    finally { Set-Location -LiteralPath $here.Path; Remove-Item -LiteralPath $stepFolder -Recurse -Force -ErrorAction SilentlyContinue }
    $bothReached = [pscustomobject]@{ Address = '10.0.0.2'; Servers = @([pscustomobject]@{ Name = 'a.example'; Reached = $true }, [pscustomobject]@{ Name = 'b.example'; Reached = $true }) }
    Assert-SelfTestEqual 'a guest that reaches every server has a network' '' (Get-NetworkProblem $bothReached)
    $bothReached.Servers[1].Reached = $false
    Assert-SelfTestEqual 'one that misses a server has not, and the server and its own address are named' 'the guest does not reach b.example (its own address: 10.0.0.2)' (Get-NetworkProblem $bothReached)
    $bothReached.Servers[0].Reached = $false
    $bothReached.Address = ''
    Assert-SelfTestEqual 'both, and no address' 'the guest does not reach a.example or b.example (its own address: none)' (Get-NetworkProblem $bothReached)
    Assert-SelfTestEqual 'a look that brought nothing back is no network' @('the guest did not say what it reaches', 'the guest did not say what it reaches') @((Get-NetworkProblem $null), (Get-NetworkProblem ([pscustomobject]@{ Address = '10.0.0.2'; Servers = @() })))
    # Every mode looks at the network before anything else on the guest, and restarts the adapter once. The code is found
    # by the heading over the run, below.
    $own = [System.IO.File]::ReadAllText((Join-Path $PSScriptRoot 'Invoke-ExchangeSignIn.ps1'))
    $own = $own.Substring($own.LastIndexOf('# THE RUN'))
    $lookAt = $own.IndexOf('$look = Invoke-Command -Session $session -ScriptBlock $NetworkLook')
    Assert-SelfTestEqual 'the network is looked at before the preflight, the first page and the browser' @($true, $true, $true) @(($lookAt -gt 0 -and $lookAt -lt $own.IndexOf("if (`$Mode -eq 'Preflight') {")), ($lookAt -lt $own.IndexOf("'preflight 1: ")), ($lookAt -lt $own.IndexOf('$r = Invoke-TypedStep ')))
    Assert-SelfTestEqual 'and the adapter restarted once at most' 1 ([regex]::Matches($own, 'ArgumentList \d+, \$true')).Count
    Assert-SelfTestEqual 'and everything the run says goes through Show-Line, which hides the addresses' 1 ([regex]::Matches($own, '(?<!-)\bSay\b')).Count
    $attachErrors = $null
    $attachAst = [System.Management.Automation.Language.Parser]::ParseInput((Get-RunningOutlookAttachText), [ref] $null, [ref] $attachErrors)
    $attachNames = @($attachAst.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $false) | ForEach-Object { $_.Name })
    Assert-SelfTestEqual 'and the text a helper process is handed parses, and defines Connect-RunningOutlook and the session check it needs' @('Test-OutlookInThisSession', 'Connect-RunningOutlook', 0) ($attachNames + @(@($attachErrors).Count))
    exit (Complete-SelfTest)
}

# =============================================================================================
# THE RUN
# =============================================================================================
# The record of this script's own checkout, and not of -RepoRoot: that is only where the credential files are.
$testbed = Get-Content -LiteralPath (Join-Path (Split-Path -Parent $PSScriptRoot) 'testbed.json') -Raw | ConvertFrom-Json
$problem = Get-ExchangeVmProblem $VMName $testbed
if ($null -ne $problem) { Write-Host $problem; exit 4 }


if ($Mode -eq 'AddAccount' -and [string]::IsNullOrWhiteSpace($Account)) { Write-Host 'REFUSING: -Mode AddAccount needs -Account <address>: which mailbox to add is never a default.'; exit 4 }
$owa = ($Mode -eq 'OwaSignIn' -or $Mode -eq 'OwaSignOut')
# The address of every recorded account, from its credential file.
$addressOf = { param([string] $File) & (Join-Path $PSScriptRoot 'Get-ExchangeCredential.ps1') -RepoRoot $RepoRoot -AddressOf $File }
try { $known = @(Get-ExchangeAccounts $testbed $addressOf) }
catch { Write-Host "REFUSING: an account's address could not be read from its credential file - $($_.Exception.Message)"; exit 4 }
$resolved = Resolve-ExchangeAccount $Account $known
if ($owa) { $owaProblem = Get-OwaAccountProblem $Account $resolved; if ($null -ne $owaProblem) { Write-Host $owaProblem; exit 4 } }
# For Outlook on the web every guest step reads the InPrivate Edge window instead of Outlook's.
$GuestFlags = ''
if ($owa) { $GuestFlags = ' -Browser' }
if ($null -ne $resolved.Problem) { Write-Host $resolved.Problem; exit 4 }
# Every line of the run.
function Show-Line([string] $Text) { Say (Hide-AccountAddress $Text $known) }
$guestCred = & (Join-Path $PSScriptRoot 'Get-GuestCredential.ps1') -RepoRoot $RepoRoot -VMName $VMName
$credential = & (Join-Path $PSScriptRoot 'Get-ExchangeCredential.ps1') -RepoRoot $RepoRoot -Account $resolved.Account
# Read before the line below it: $account and the parameter -Account are one variable to PowerShell.
$oneNamed = -not [string]::IsNullOrWhiteSpace($Account)
$account = $credential.Account
$hasTotp = [bool]$credential.HasTotp
$credential = $null

$guest = @(Get-CimInstance -Namespace 'root\virtualization\v2' -ClassName 'Msvm_ComputerSystem' -Filter "ElementName='$VMName'")
if ($guest.Count -ne 1) { Write-Host "REFUSING: expected one Msvm_ComputerSystem named '$VMName', found $($guest.Count)."; exit 4 }
$keyboard = @($guest[0] | Get-CimAssociatedInstance -ResultClassName 'Msvm_Keyboard')
if ($keyboard.Count -lt 1) { Write-Host "REFUSING: '$VMName' has no synthetic keyboard."; exit 4 }
$keyboard = $keyboard[0]

function Send-Text([string] $Text) {
    $r = Invoke-CimMethod -InputObject $keyboard -MethodName 'TypeText' -Arguments @{ asciiText = $Text }
    if ($r.ReturnValue -ne 0) { throw "the synthetic keyboard refused the text (TypeText returned $($r.ReturnValue))" }
}
function Send-Enter {
    $r = Invoke-CimMethod -InputObject $keyboard -MethodName 'TypeKey' -Arguments @{ keyCode = [uint32]0x0D }
    if ($r.ReturnValue -ne 0) { throw "the synthetic keyboard refused Enter (TypeKey returned $($r.ReturnValue))" }
}

$session = Open-TestbedSession -VMName $VMName -Credential $guestCred -Say { param($line) Show-Line $line }

# A step that only reads or clicks: runs it in session 1 and waits for it.
function Invoke-GuestStep([string] $Arguments, [int] $Timeout = 300) {
    $lines = Invoke-Command -Session $session -ScriptBlock $GuestStepCall -ArgumentList ($Arguments + $GuestFlags), $Timeout, 'C:\OutlookAI-Q5'
    return (ConvertFrom-StepStatus @($lines))
}

# A step the host types into: the guest holds the focus in a background job while the host types.
function Invoke-TypedStep([string] $Step, [scriptblock] $GetText, [int] $WaitSeconds) {
    Invoke-Command -Session $session -ScriptBlock {
        param($s, $w, $g)
        Remove-Item "C:\OutlookAI-Q5\exchange\signin\$s.status.txt", "C:\OutlookAI-Q5\exchange\signin\$s.go" -Force -ErrorAction SilentlyContinue
        $global:typedStepJob = Start-Job -ScriptBlock {
            param($s, $w, $g)
            Set-ExecutionPolicy -Scope Process Bypass -Force
            Set-Location C:\OutlookAI-Q5
            # ps51-native-stderr-ok: a PowerShell script on the guest, not a program, run inside an Invoke-Command block where the host's 'Stop' does not apply - the remote session's default is 'Continue'
            & .\Register-InteractiveTask.ps1 -RunLevel Limited -TimeoutSeconds ($w + 200) -Script "& 'C:\OutlookAI-Q5\Connect-ExchangeAccount.ps1' -Step $s -WaitSeconds $w -HoldSeconds 60$g" *>&1 | Out-Null
        } -ArgumentList $s, $w, $g
    } -ArgumentList $Step, $WaitSeconds, $GuestFlags

    $status = $null
    $deadline = (Get-Date).AddSeconds($WaitSeconds + 90)
    while ((Get-Date) -lt $deadline) {
        $lines = Invoke-Command -Session $session -ScriptBlock { param($s) $p = "C:\OutlookAI-Q5\exchange\signin\$s.status.txt"; if (Test-Path $p) { Get-Content $p } } -ArgumentList $Step
        $status = ConvertFrom-StepStatus @($lines)
        if ($status.State -ne 'NONE') { break }
        Start-Sleep -Milliseconds 500
    }

    $typed = $false
    if (Test-MayType $status $Step) {
        $text = & $GetText
        try { Send-Text $text } finally { $text = $null }
        Invoke-Command -Session $session -ScriptBlock { param($s) Set-Content -Path "C:\OutlookAI-Q5\exchange\signin\$s.go" -Value 'typed' } -ArgumentList $Step
        Start-Sleep -Seconds 2
        $after = ConvertFrom-StepStatus @(Invoke-Command -Session $session -ScriptBlock { param($s) Get-Content "C:\OutlookAI-Q5\exchange\signin\$s.status.txt" } -ArgumentList $Step)
        if ($after.State -eq 'DONE') { Send-Enter; $typed = $true }
        else { Show-Line "  the focus did not hold while typing ($($after.State)) - Enter NOT pressed" }
    }
    Invoke-Command -Session $session -ScriptBlock { if ($global:typedStepJob) { $null = Wait-Job $global:typedStepJob -Timeout 240; Remove-Job $global:typedStepJob -Force } } | Out-Null
    return [pscustomobject]@{ Status = $status; Typed = $typed }
}

$exit = 1
try {
    # Every guest step is a scheduled task that starts powershell.exe with -WindowStyle Hidden. Windows Terminal, the
    # default console of Windows 11, ignores that, and a window that shows can take the focus the host is about to
    # type into. This per-user setting (For developers > Terminal: Windows Console Host) gives the consoles back to
    # conhost, which hides them.
    Invoke-Command -Session $session -ScriptBlock {
        $key = 'HKCU:\Console\%%Startup'
        if (-not (Test-Path -LiteralPath $key)) { New-Item -Path $key -Force | Out-Null }
        Set-ItemProperty -LiteralPath $key -Name DelegationConsole -Value '{B23D10C0-E52E-411E-9D5B-C09FDF709C7D}'
        Set-ItemProperty -LiteralPath $key -Name DelegationTerminal -Value '{B23D10C0-E52E-411E-9D5B-C09FDF709C7D}'
    }

    # The network, before anything that needs it: Defender's update, a sign-in page, the mailboxes.
    $NetworkLook = {
        param([int] $Seconds, [bool] $RestartAdapter)
        if ($RestartAdapter) { Get-NetAdapter | Where-Object { $_.Status -eq 'Up' } | Restart-NetAdapter -Confirm:$false }
        $deadline = (Get-Date).AddSeconds($Seconds)
        while ($true) {
            $servers = @(foreach ($name in 'login.microsoftonline.com', 'outlook.office365.com') {
                    $client = New-Object System.Net.Sockets.TcpClient
                    $reached = $false
                    try { $reached = $client.ConnectAsync($name, 443).Wait(5000) } catch { $reached = $false } finally { $client.Close() }
                    [pscustomobject]@{ Name = $name; Reached = $reached }
                })
            if (@($servers | Where-Object { -not $_.Reached }).Count -eq 0 -or (Get-Date) -ge $deadline) { break }
            Start-Sleep -Seconds 3
        }
        $own = @(Get-NetIPAddress -AddressFamily IPv4 -ErrorAction SilentlyContinue | Where-Object { $_.IPAddress -ne '127.0.0.1' } | ForEach-Object { [string]$_.IPAddress })
        [pscustomobject]@{ Address = ($own -join ', '); Servers = $servers }
    }
    # How long preflight 2 waits for an account to be connected: longer when the network has only just come back.
    $connectWaitSeconds = 60
    Show-Line 'network: does the guest reach Microsoft 365?'
    $look = Invoke-Command -Session $session -ScriptBlock $NetworkLook -ArgumentList 15, $false
    $networkProblem = Get-NetworkProblem $look
    if ($networkProblem) {
        Show-Line "  no: $networkProblem - restarting its network adapter, which makes it ask for a new address"
        $look = Invoke-Command -Session $session -ScriptBlock $NetworkLook -ArgumentList 90, $true
        $networkProblem = Get-NetworkProblem $look
        if ($networkProblem) {
            Show-Line "  NO NETWORK: $networkProblem, also after its adapter was restarted. No sign-in can work, and none has to have lapsed: -Mode Reauth cannot fix this. Look at the host's own internet and at the VM's switch ('Default Switch')."
            exit 1
        }
        $connectWaitSeconds = 300
    }
    Show-Line "  yes (its own address: $($look.Address))"

    if ($Mode -eq 'Preflight') {
        Show-Line 'preflight 1: Defender signatures, so that Outlook''s Object Model Guard does not prompt'
        $av = Invoke-Command -Session $session -ScriptBlock {
            $updated = $true
            try { Update-MpSignature -ErrorAction Stop } catch { $updated = $false }
            $state = 0x10
            $deadline = (Get-Date).AddMinutes(3)
            do {
                $product = Get-CimInstance -Namespace root/SecurityCenter2 -ClassName AntiVirusProduct | Where-Object { $_.displayName -eq 'Windows Defender' } | Select-Object -First 1
                if ($null -ne $product) { $state = [int]$product.productState }
                if (($state -band 0xFF) -eq 0) { break }
                Start-Sleep -Seconds 10
            } while ((Get-Date) -lt $deadline)
            # Right after an update Defender's WMI provider can answer "Provider load failure". The age is a detail; the
            # answer is Security Center's state, above.
            $age = -1
            try { $age = (Get-MpComputerStatus -ErrorAction Stop).AntivirusSignatureAge } catch { $age = -1 }
            [pscustomobject]@{ Updated = $updated; State = $state; Age = $age }
        }
        if (($av.State -band 0xFF) -ne 0) {
            Show-Line ('  Security Center still reports the definitions out of date (0x{0:X6}, update ran: {1}) - a live run would meet the guard''s prompts' -f $av.State, $av.Updated)
            exit 1
        }
        Show-Line ('  up to date (productState 0x{0:X6}); signatures {1} day(s) old' -f $av.State, $av.Age)
        if ($DefenderOnly) { exit 0 }
        $allSignedIn = $true
        $alerts = $null
        foreach ($recordedAccount in @(Get-PreflightAccounts $known $oneNamed $account)) {
            $recorded = $recordedAccount.Address
            Show-Line "preflight 2: is the $($recordedAccount.Role) ($recorded) still signed in?"
            $v = Invoke-GuestStep "-Step Verify -Account '$recorded' -WaitSeconds $connectWaitSeconds" ($connectWaitSeconds + 240)
            Show-Line "  $($v.State) $($v.Detail -join ' | ')"
            if ($v.State -ne 'SIGNED-IN') {
                # Office's alerts since the running Outlook started, read once: with an old-copy alert no sign-in helps.
                if ($null -eq $alerts) {
                    $alerts = @(Invoke-Command -Session $session -ScriptBlock {
                            $outlook = @(Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue | Sort-Object StartTime)
                            if ($outlook.Count -gt 0) {
                                Get-WinEvent -FilterHashtable @{ LogName = 'OAlerts'; Id = 300; StartTime = $outlook[0].StartTime } -ErrorAction SilentlyContinue | ForEach-Object {
                                    [pscustomobject]@{ Utc = $_.TimeCreated.ToUniversalTime().ToString('s') + 'Z'; Text = [string]$_.Message }
                                }
                            }
                        })
                }
                Show-Line ('  ' + (Get-NotSignedInAdvice $recordedAccount.Role @($v.Detail) $alerts ([string]@($testbed.exchangeVm.checkpoints)[-1])))
                $allSignedIn = $false
            }
        }
        if (-not $allSignedIn) { exit 1 }
        exit 0
    }

    if ($Mode -eq 'OwaSignOut') {
        Show-Line 'Outlook on the web: signing out and closing every InPrivate Edge window'
        $o = Invoke-GuestStep "-Step SignOutBrowser -WaitSeconds 60"
        Show-Line "  $($o.State) $($o.Detail -join ' | ')"
        if ($o.State -eq 'DONE') { $exit = 0 }
        exit $exit
    }
    if ($Mode -eq 'OwaSignIn') {
        Show-Line "step 0: Outlook on the web for $account in an InPrivate Edge window"
        $o = Invoke-GuestStep "-Step OpenBrowser -WaitSeconds 60"
        Show-Line "  $($o.State) $($o.Detail -join ' | ')"
        if ($o.State -ne 'DONE') { exit 1 }
        Start-Sleep -Seconds 8
        Show-Line "step 1: the address ($account)"
        $r = Invoke-TypedStep -Step 'Address' -GetText { $account } -WaitSeconds $PageWaitSeconds
        if (-not $r.Typed) { Show-Line "  stopped: $($r.Status.State) $($r.Status.Detail -join ' | ')"; exit 1 }
        Start-Sleep -Seconds 3
    }

    if ($Mode -eq 'AddAccount') {
        Show-Line "step 0: Outlook's own Add Account dialog (ExecuteMso AddAccount)"
        $o = Invoke-GuestStep "-Step OpenAddAccount -WaitSeconds 60"
        Show-Line "  $($o.State) $($o.Detail -join ' | ')"
        if ($o.State -ne 'DONE') { exit 1 }
        Start-Sleep -Seconds 2
    }

    if ($Mode -eq 'NewProfile' -or $Mode -eq 'AddAccount') {
        if ($StartOutlook -and $Mode -eq 'NewProfile') {
            Show-Line 'starting Outlook in session 1, NOT elevated (no profile yet: it opens its account setup)'
            Invoke-Command -Session $session -ScriptBlock {
                Set-ExecutionPolicy -Scope Process Bypass -Force
                Set-Location C:\OutlookAI-Q5
                # ps51-native-stderr-ok: a PowerShell script on the guest, not a program, run inside an Invoke-Command block where the host's 'Stop' does not apply - the remote session's default is 'Continue'
                & .\Register-InteractiveTask.ps1 -RunLevel Limited -TimeoutSeconds 120 -Script "Start-Process 'C:\Program Files\Microsoft Office\root\Office16\OUTLOOK.EXE'" *>&1 | Out-Null
            }
            Start-Sleep -Seconds 20
        }
        Show-Line "step 1: the address ($account)"
        $r = Invoke-TypedStep -Step 'Address' -GetText { $account } -WaitSeconds $PageWaitSeconds
        if (-not $r.Typed) { Show-Line "  stopped: $($r.Status.State) $($r.Status.Detail -join ' | ')"; exit 1 }
    }

    # What follows the address: a sign-in page, or Outlook's own dialog alone when Windows still holds this account's
    # sign-in. When neither shows in time, step 2 waits for the password field and reports what stands there instead.
    $added = $false
    if ($Mode -eq 'NewProfile' -or $Mode -eq 'AddAccount') {
        $after = 'WAIT'
        $afterDeadline = (Get-Date).AddSeconds($PageWaitSeconds)
        while ($after -eq 'WAIT' -and (Get-Date) -lt $afterDeadline) {
            $page = Invoke-GuestStep "-Step Page -WaitSeconds 5"
            $after = Get-AfterAddressAction (Get-PageKind $page)
            if ($after -eq 'WAIT') { Start-Sleep -Seconds 2 }
        }
        if ($after -eq 'STOP-MAINTAINER') { Show-Line "  STOPPED FOR THE MAINTAINER: Microsoft asks for a second factor before the password page - $($page.Detail -join ' | ')"; exit 5 }
        if ($after -eq 'FAIL') { Show-Line "  stopped: the address did not lead to a sign-in - $($page.Detail -join ' | ')"; exit 1 }
        $added = ($after -eq 'ADDED')
        if ($added) { Show-Line 'steps 2 to 4: no sign-in page - Windows still held this account''s sign-in, and Outlook says the account is added' }
    }

    if (-not $added) {
    Show-Line 'step 2: the password (typed from the host; never shown)'
    $r = Invoke-TypedStep -Step 'Password' -WaitSeconds $PageWaitSeconds -GetText {
        $secure = (& (Join-Path $PSScriptRoot 'Get-ExchangeCredential.ps1') -RepoRoot $RepoRoot -Account $account).Password
        $bstr = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($secure)
        try { [Runtime.InteropServices.Marshal]::PtrToStringBSTR($bstr) } finally { [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr) }
    }
    if (-not $r.Typed) {
        Show-Line "  stopped: $($r.Status.State) $($r.Status.Detail -join ' | ')"
        $page = Invoke-GuestStep "-Step Page -WaitSeconds 5"
        Show-Line "  the page showing instead: $($page.Detail -join ' | ')"
        if ((Get-PageKind $page) -eq 'MFA') { Show-Line '  STOPPED FOR THE MAINTAINER: Microsoft asks for a second factor before the password page (above).'; exit 5 }
        exit 1
    }

    Show-Line 'step 3: what the sign-in asks for next (read, nothing typed)'
    $page = Invoke-GuestStep "-Step Page -WaitSeconds 20"
    $kind = Get-PageKind $page
    Show-Line "  $kind - $($page.Detail -join ' | ')"
    switch (Get-AfterPasswordAction $kind $hasTotp) {
        'TYPE' {
            $r = Invoke-TypedStep -Step 'Code' -WaitSeconds 25 -GetText {
                (& (Join-Path $PSScriptRoot 'Get-ExchangeCredential.ps1') -RepoRoot $RepoRoot -Account $account -TotpCode -MinimumValiditySeconds 12).Code
            }
            if ($r.Typed) { Show-Line '  a code was asked for and typed' }
            else { Show-Line "  stopped: $($r.Status.State) $($r.Status.Detail -join ' | ')"; exit 1 }
        }
        'STOP-MAINTAINER' {
            if ($kind -eq 'CODE') { Show-Line "  STOPPED FOR THE MAINTAINER: Microsoft asks $account for a verification code, and its credential file holds no TOTP secret - nothing was typed." }
            else { Show-Line "  STOPPED FOR THE MAINTAINER: Microsoft asks $account for a second factor or its registration (the page's words above) - nothing was clicked, 'Skip for now' included." }
            exit 5
        }
        'FAIL' { Show-Line "  stopped: the sign-in did not move past the password ($kind)"; exit 1 }
        default { Show-Line '  no code asked for' }
    }

    if ($Mode -eq 'OwaSignIn') {
        Show-Line 'step 4: "Stay signed in?" - No'
        $c = Invoke-GuestStep "-Step Choose -ControlName 'No' -WaitSeconds 40"
        Show-Line "  $($c.State) $($c.Detail -join ' | ')"
        $v = Invoke-GuestStep "-Step Verify -WaitSeconds 120"
        Show-Line "step 5: $($v.State) $($v.Detail -join ' | ')"
        if ($v.State -eq 'SIGNED-IN') { $exit = 0 }
        exit $exit
    }

    Show-Line "step 4: decline signing in to all apps and registering the device"
    $c = Invoke-GuestStep "-Step Choose -ControlName 'No, this app only' -WaitSeconds 40"
    Show-Line "  $($c.State) $($c.Detail -join ' | ')"
    }

    if ($Mode -eq 'NewProfile' -or $Mode -eq 'AddAccount') {
        # Outlook now finds and sets up the mailbox, in a page or two of its own dialog. Read until it says added or failed;
        # each page is printed once, so that a failure shows what Outlook said.
        Show-Line "step 4b: Outlook's setup dialog, until it says the account is added (read, nothing clicked)"
        $outcome = 'SETUP-BUSY'
        $seenPages = @{}
        $setupDeadline = (Get-Date).AddSeconds(240)
        while ((Get-Date) -lt $setupDeadline) {
            $page = Invoke-GuestStep "-Step Page -WaitSeconds 10"
            $outcome = Get-PageKind $page
            $text = $page.Detail -join ' | '
            if (-not $seenPages.ContainsKey($text)) { $seenPages[$text] = $true; Show-Line "  $outcome - $text" }
            if (@('SETUP-ADDED', 'SETUP-FAILED', 'SETUP-START', 'MFA', 'CODE', 'PASSWORD', 'ERROR') -contains $outcome) { break }
            Start-Sleep -Seconds 3
        }
        if ($outcome -eq 'MFA') { Show-Line '  STOPPED FOR THE MAINTAINER: Microsoft asks for a second factor or its registration (above) - nothing was clicked.'; exit 5 }
        if ($outcome -ne 'SETUP-ADDED') { Show-Line "  stopped: Outlook's setup did not report the account added ($outcome)"; exit 1 }

        Show-Line "step 5: clear 'Set up Outlook Mobile on my phone, too', then Done"
        $c = Invoke-GuestStep "-Step Choose -ControlName 'Set up Outlook Mobile on my phone, too' -WaitSeconds 30"
        Show-Line "  $($c.State) $($c.Detail -join ' | ')"
        # The box comes with a profile's first account. The last page of a second one may not have it, and a box that is
        # not there sends nobody to a set-up page for the phone.
        if ($c.State -ne 'DONE' -and -not ($Mode -eq 'AddAccount' -and $c.State -eq 'NOT-FOUND')) { exit 1 }
        $c = Invoke-GuestStep "-Step Choose -ControlName 'Done' -WaitSeconds 30"
        Show-Line "  $($c.State) $($c.Detail -join ' | ')"
        if ($c.State -ne 'DONE') { exit 1 }
        # The last page. A second account is in the profile then, but the running Outlook does not have it yet.
        if ($Mode -eq 'AddAccount' -and $text -match 'You need to restart Outlook') {
            Show-Line 'step 6: none - Outlook has the new account only after a restart. Restart the guest, start Outlook, then -Mode Preflight checks every account'
            exit 0
        }
        Start-Sleep -Seconds 20
    }

    Show-Line 'step 6: verify over COM'
    $v = Invoke-GuestStep "-Step Verify -Account '$account' -WaitSeconds 120"
    Show-Line "  $($v.State) $($v.Detail -join ' | ')"
    if ($v.State -eq 'SIGNED-IN') { $exit = 0 }
}
finally {
    Remove-PSSession $session
}
exit $exit
