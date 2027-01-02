# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

<#
.SYNOPSIS
    Gives a mail account of a test guest a signature, by asking the installed mail server to make it. The live tests need
    one on the identity account for new mail.

.DESCRIPTION
    Runs on an Outlook test guest under Windows PowerShell 5.1, in session 1 and with the same rights as the Outlook that
    runs there: Register-InteractiveTask.ps1 -RunLevel Limited, because the mail server attaches to Outlook through COM. It
    needs OutlookMapiInterop.ps1 and McpStdioClient.ps1 beside it.

    The account has to be there first (Testbed/README.md section 1 step 7). Without it the signature would be made and
    belong to no account, so this script asks for the account before it writes anything.

    It writes nothing itself. It calls the tool manage_signature, which writes the signature's files (.htm, .rtf and .txt:
    each mail format reads only its own) and sets it as the account's default, and then asks list_signatures whether both
    are there. That is OutlookAI's answer about its own work. To be sure, read 'New Signature' under the account's subkey of
    the profile's 9375CFF0413111d3B88A00104B2A6676 key. Whether Outlook then puts the signature in a new mail is what
    LiveDraftOptionsTests checks.

    It can be run again. A signature of the name that is there already keeps its text, and only becomes the account's default,
    unless a new text is given in every form (-BodyRtf).

    The name may not begin with OutlookAI-McpTest-. The live tests delete signatures of that name, and this one has to stay.

    Exit codes: 0 made and read back; 2 made, and the account's default could not be read; an error otherwise.

.PARAMETER Account
    The account's address, as list_accounts gives it.

.PARAMETER SignatureName
    What the signature is called. May not begin with OutlookAI-McpTest-.

.PARAMETER BodyText
    The text of the signature. A new signature's HTML and RTF are made from it when -BodyHtml and -BodyRtf are left out.

.PARAMETER BodyHtml
    The HTML of the signature.

.PARAMETER BodyRtf
    The RTF of the signature. To change the text of a signature that exists already, give -BodyHtml and -BodyRtf beside
    -BodyText: the server refuses a change that leaves out a form the signature has, and then nothing is written.

.PARAMETER Scope
    For which mail it becomes the account's default: 'new', 'reply' or 'both'. The live tests need 'new'.

.PARAMETER OutlookProfile
    The Outlook profile the account belongs to. On the guests that is the live tests' own.

.PARAMETER ServerExe
    The mail server, as Testbed/host/Publish-GuestPayload.ps1 stages it.

.PARAMETER ReplyTimeoutSeconds
    How long to wait for each answer of the mail server.

.PARAMETER ExpectedUser
    The users the guest guard accepts (Assert-TestbedGuest in OutlookMapiInterop.ps1).

.PARAMETER Execute
    Write. Without it only the plan is printed.

.EXAMPLE
    .\Set-AccountSignature.ps1 -Account identity@vm.invalid -SignatureName 'Identity' -BodyText 'OutlookAI testbed identity account.' -Execute
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)] [string] $Account,
    [string] $SignatureName = 'Identity',
    [string] $BodyText = 'OutlookAI testbed identity account.',
    [string] $BodyHtml,
    [string] $BodyRtf,
    [ValidateSet('new', 'reply', 'both')] [string] $Scope = 'new',
    [string] $OutlookProfile = 'OutlookAI-Tier',
    [string] $ServerExe = 'C:\OutlookAI-Q5\server\OutlookAI.McpServer.exe',
    [int]    $ReplyTimeoutSeconds = 300,
    [string[]] $ExpectedUser = @('vmadmin'),
    [switch] $Execute
)

$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\OutlookMapiInterop.ps1"
. "$PSScriptRoot\McpStdioClient.ps1"

# What manage_signature is asked. A signature that is there already has an HTML and an RTF form too, and the server refuses a
# change that leaves one out. So with only a text, it is made the default as it is.
function Get-SignatureCall([bool] $IsThere, [string] $Name, [string] $Text, [string] $Html, [string] $Rtf, [hashtable] $DefaultFor) {
    $call = @{ name = $Name; default_for = $DefaultFor }
    if ($IsThere -and -not $Html -and -not $Rtf) {
        $call['action'] = 'set_default'
        return $call
    }
    $call['action'] = 'create'
    if ($IsThere) { $call['action'] = 'update' }
    $call['body_text'] = $Text
    if ($Html) { $call['body_html'] = $Html }
    if ($Rtf) { $call['body_rtf'] = $Rtf }
    return $call
}

if ($SignatureName -like 'OutlookAI-McpTest-*') {
    throw @"
REFUSING: '$SignatureName' uses the prefix the live suite reserves for its own signatures.

The identity account needs a signature that the live tests treat as a person's own. The suite
creates and deletes OutlookAI-McpTest-* signatures, and proves with a SHA-256 snapshot that it left
every other one as it was. With that prefix the suite may delete this one.
"@
}

Write-Host "account        : $Account"
Write-Host "signature      : $SignatureName"
Write-Host "scope          : $Scope"
Write-Host "profile        : $OutlookProfile"
Write-Host "server         : $ServerExe"
Write-Host ''

if (-not $Execute) {
    Write-Host 'Dry run. Nothing written. Re-run with -Execute.'
    Write-Host 'Remember the ordering: the ACCOUNT must already exist (Testbed/README.md section 1, step 7).'
    return
}

Assert-TestbedGuest -ExpectedUser $ExpectedUser

if (-not (Test-Path -LiteralPath $ServerExe)) {
    throw @"
The MCP server is not at $ServerExe

The guest has no .NET SDK, so nothing can be built here. Publish on the host and copy it in:
    pwsh -File Testbed/host/Publish-GuestPayload.ps1
    pwsh -File Testbed/host/Copy-ToGuest.ps1 -VMName <the guest> -Path .work\testbed-payload\McpServer.zip -Destination C:\OutlookAI-Q5\McpServer.zip
then on the guest: Expand-Archive C:\OutlookAI-Q5\McpServer.zip -DestinationPath C:\OutlookAI-Q5\server -Force
-VMName is mandatory: several testbed VMs coexist and nothing guesses which.
"@
}

# ---- Through the mail server.
$session = $null

try {
    $session = Start-McpStdioServer -ServerExe $ServerExe -ClientName 'set-signature' -TimeoutSeconds $ReplyTimeoutSeconds

    # 1. The account has to be there before anything is written.
    $accounts = Invoke-McpTool -Session $session -Tool 'list_accounts' -Id 10

    # The store each account delivers to is printed too. An account that delivers into the wrong store shows only later, as
    # tests that time out while they wait for mail.
    $addresses = @()
    foreach ($a in $accounts.accounts) {
        $addresses += $a.smtpAddress
        Write-Host ("  {0,-28} delivers to: {1}" -f $a.smtpAddress, $a.deliveryStore)
    }

    if ($addresses -notcontains $Account) {
        throw @"
No account with the address '$Account' on this profile.

The signature binding is written onto an ACCOUNT's registry subkey, so the account has to exist
first. Testbed/guest/New-TierProfile.ps1 makes the tier profile with its account and
Testbed/guest/Add-IdentityAccount.ps1 the identity account: run the one that is missing, as
Testbed/README.md section 1 orders them, and then this again.

Accounts this profile does have: $($addresses -join ', ')
"@
    }

    # 2. Make it, change it, or only make it the default.
    $signatures = Invoke-McpTool -Session $session -Tool 'list_signatures' -Id 11
    $isThere = @($signatures.signatures | Where-Object { $_.name -ieq $SignatureName }).Count -gt 0
    $callArgs = Get-SignatureCall $isThere $SignatureName $BodyText $BodyHtml $BodyRtf @{ profile = $OutlookProfile; account = $Account; scope = $Scope }
    Write-Host "signature '$SignatureName' -> $($callArgs['action'])"
    if ($callArgs['action'] -eq 'set_default') {
        Write-Host '  It is there already and keeps the text it has. To change that, give -BodyText, -BodyHtml and -BodyRtf.'
    }

    # A refusal by the server throws with what it said.
    [void](Invoke-McpTool -Session $session -Tool 'manage_signature' -Arguments $callArgs -Id 12)

    # 3. Read it back.
    $after = Invoke-McpTool -Session $session -Tool 'list_signatures' -Id 13

    $present = $false
    foreach ($s in $after.signatures) {
        if ($s.name -ieq $SignatureName) { $present = $true }
    }
    if (-not $present) {
        throw "manage_signature reported success and list_signatures does not show '$SignatureName'. Do not continue."
    }

    # Files alone do not say that the account uses them, so the default is read too, in the profile it was set in. A missing
    # answer means that it could not be read, and is reported as that.
    $bound = $null
    foreach ($p in $after.profiles) {
        if ($p.name -ieq $OutlookProfile) {
            foreach ($assignment in $p.accounts) {
                if ($assignment.account -ieq $Account) { $bound = $assignment }
            }
        }
    }

    if ($null -eq $bound) {
        Write-Warning "The signature exists, and no per-account assignment could be read for '$Account'."
        Write-Warning 'That is UNKNOWN, not "absent" - the reader reports missing state as unknown by design.'
        Write-Warning 'Check it in Outlook (File > Options > Mail > Signatures) before trusting this machine:'
        Write-Warning 'LiveDraftOptionsTests asserts SignatureInjected, and it will simply fail if the binding'
        Write-Warning 'is not really there.'
        exit 2
    }

    Write-Host ''
    Write-Host ("  account       : {0}" -f $bound.account)
    Write-Host ("  new message   : {0}" -f $bound.newMessage)
    Write-Host ("  reply/forward : {0}" -f $bound.replyForward)

    $newOk = ($Scope -eq 'reply') -or ($bound.newMessage -ieq $SignatureName)
    $replyOk = ($Scope -eq 'new') -or ($bound.replyForward -ieq $SignatureName)
    if (-not $newOk -or -not $replyOk) {
        throw "The assignment does not match what was asked for (scope '$Scope'). Do not continue: the live tests need this account's signature in its new mails."
    }

    Write-Host ''
    Write-Host "Verified. Outlook picks the assignment up at its next start."
}
finally {
    # The server ends when its input closes. It is given time for that, because its COM host is attached to Outlook.
    [void](Stop-McpStdioServer -Session $session)
}
