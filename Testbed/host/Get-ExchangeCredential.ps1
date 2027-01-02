# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1
<#
.SYNOPSIS
    Reads the Exchange VM's sign-in from the gitignored live-fixtures directory, and makes a fresh
    verification code from it. Never prints, logs or writes either.

.DESCRIPTION
    THIS FILE HOLDS NO CREDENTIAL AND MUST NEVER HOLD ONE: this repository is public. It names the one place
    where the Exchange VM's credentials are, and their shape, so that no other script holds one. There is one
    file for each account:

        McpServer/OutlookAI.McpServer.Tests/live-fixtures/exchange-credentials.json          (the VM's first mailbox)
        McpServer/OutlookAI.McpServer.Tests/live-fixtures/exchange-credentials-<name>.json   (any other account)

    gitignored by the `McpServer/**/live-fixtures/` rule, beside vm-credentials.json. The shape:

        {
          "account":       "<the mailbox's sign-in address>",
          "passwordDpapi": "<ConvertFrom-SecureString of the password>",
          "totpUriDpapi":  "<ConvertFrom-SecureString of the otpauth://totp/... URI>"   (optional),
          "protection":    "<a note>", "storedUtc": "<when>", "why": "<why>"
        }

    The two secrets are Windows DPAPI blobs in the CurrentUser scope, as ConvertFrom-SecureString writes them
    without a -Key. Only the Windows user who stored them can read them back, and only on the same PC. No
    script writes these files: a person stores them.

    WHICH FILE. Without -Account, exchange-credentials.json. With -Account <address>, the one file whose
    "account" field is that address, whatever its case. It refuses when no file has it, or more than one. To
    choose it reads only the "account" field and decrypts nothing.

    THE ADDRESS. No real mailbox's address stands in this repository. Testbed/testbed.json names each account
    of the Exchange VM by its role and its credential file, and -AddressOf <file name> gives that file's
    "account" field. New-LiveTestSettings.ps1 and Invoke-ExchangeSignIn.ps1 ask it at run time.

    WITHOUT A VERIFICATION SECRET (an empty or absent totpUriDpapi) an account signs in with its password
    alone. -TotpCode then refuses with a message that begins with 'NO TOTP SECRET', so that the caller can say
    that Microsoft asked for a code nobody can make here. The credential object says it as HasTotp.

    WHERE THE SECRETS GO. They are decrypted here alone, in memory, on the host, at the moment of a sign-in.
    The password leaves this script as a SecureString. The verification secret never leaves it; a code of six
    digits does. Neither goes to a stream, a log, a file or the console, here or in
    Testbed/host/Invoke-ExchangeSignIn.ps1, which types them into the guest's sign-in window through the VM's
    keyboard. So no process and no file on the guest holds a copy; there is only the token cache that Windows
    keeps there for Outlook.

    THE CODE is RFC 6238 TOTP as Microsoft's authenticator uses it: HMAC-SHA1, steps of 30 seconds, six
    digits. A URI that asks for another algorithm, another number of digits, another period or a counter
    (hotp) is refused: a wrong code is a failed sign-in, and several of them lock the account.

    MODES

      (default)   returns [pscustomobject] @{ Account = <string>; Password = <SecureString>; HasTotp = <bool> }.
      -AddressOf  returns the "account" field of the one file named, as a string. It reads no secret and
                  refuses a name that is not exchange-credentials[-<name>].json.
      -TotpCode   returns [pscustomobject] @{ Code = <6 digits>; ValidUntilUtc = <DateTime> }. When the
                  current code ends within -MinimumValiditySeconds, it waits for the next one.
      -SelfTest   the published test vectors - RFC 4648 base32, RFC 4226 appendix D, RFC 6238 appendix B - and
                  the rules for the URI and the files. Reads no credential file.

.PARAMETER RepoRoot
    Repository root. Defaults to two levels above this script. From a worktree, give the main checkout:
    the credential files are gitignored and are only there.

.PARAMETER Account
    The sign-in address whose credential file to read. Without it, exchange-credentials.json.

.PARAMETER AddressOf
    The file name of one credential file - exchange-credentials.json or exchange-credentials-<name>.json -
    whose "account" field to return. Nothing is decrypted.

.PARAMETER TotpCode
    Return a fresh TOTP code instead of the credential.

.PARAMETER MinimumValiditySeconds
    With -TotpCode: the least time the returned code must still be valid for. Default 10.

.PARAMETER SelfTest
    Run the test vectors and exit 0 (all pass) or 1.

.EXAMPLE
    $cred = & Testbed/host/Get-ExchangeCredential.ps1 -RepoRoot C:\Source\SixFive7\OutlookAI

.EXAMPLE
    $cred = & Testbed/host/Get-ExchangeCredential.ps1 -RepoRoot <main checkout> -Account (& Testbed/host/Get-ExchangeCredential.ps1 -RepoRoot <main checkout> -AddressOf exchange-credentials-ai-test.json)

.EXAMPLE
    (& Testbed/host/Get-ExchangeCredential.ps1 -RepoRoot C:\Source\SixFive7\OutlookAI -TotpCode).Code

.EXAMPLE
    powershell.exe -NoProfile -File Testbed/host/Get-ExchangeCredential.ps1 -SelfTest
#>
[CmdletBinding(DefaultParameterSetName = 'Credential')]
param(
    [Parameter(ParameterSetName = 'Credential')]
    [Parameter(ParameterSetName = 'Totp')]
    [Parameter(ParameterSetName = 'Address')]
    [string] $RepoRoot,
    [Parameter(Mandatory = $true, ParameterSetName = 'Address')] [string] $AddressOf,
    [Parameter(ParameterSetName = 'Credential')]
    [Parameter(ParameterSetName = 'Totp')]
    [string] $Account,
    [Parameter(Mandatory = $true, ParameterSetName = 'Totp')] [switch] $TotpCode,
    [Parameter(ParameterSetName = 'Totp')] [ValidateRange(0, 25)] [int] $MinimumValiditySeconds = 10,
    [Parameter(Mandatory = $true, ParameterSetName = 'SelfTest')] [switch] $SelfTest
)
# Set here and not in param(): Windows PowerShell 5.1 leaves $PSScriptRoot empty while it evaluates
# param() defaults.
if (-not $PSBoundParameters.ContainsKey('RepoRoot')) { $RepoRoot = (Split-Path -Parent (Split-Path -Parent $PSScriptRoot)) }

$ErrorActionPreference = 'Stop'

# =============================================================================================
# Pure functions: no file, no credential, no clock unless one is passed in. -SelfTest tests them.
# =============================================================================================

# RFC 4648 section 6 base32, as an otpauth URI carries the secret: upper or lower case, padding and
# spaces ignored. Any other character is refused, because a mistyped secret must not give a key.
function ConvertFrom-Base32 {
    param([Parameter(Mandatory = $true)] [AllowEmptyString()] [string] $Text)

    $alphabet = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ234567'
    $clean = ($Text -replace '[\s=]', '').ToUpperInvariant()
    $bytes = New-Object System.Collections.Generic.List[byte]
    $buffer = 0
    $bits = 0
    foreach ($ch in $clean.ToCharArray()) {
        $value = $alphabet.IndexOf($ch)
        if ($value -lt 0) { throw "Not a base32 character at position $($bytes.Count): the secret is malformed (the character is not shown)." }
        $buffer = (($buffer -shl 5) -bor $value) -band 0xFFFF
        $bits += 5
        if ($bits -ge 8) {
            $bits -= 8
            $bytes.Add([byte](($buffer -shr $bits) -band 0xFF))
        }
    }
    return , $bytes.ToArray()
}

# RFC 4226 section 5.3: HMAC-SHA1 over the 8-byte big-endian counter, dynamic truncation, modulo
# 10^Digits, left-padded with zeros.
function Get-HotpValue {
    param(
        [Parameter(Mandatory = $true)] [byte[]] $Key,
        [Parameter(Mandatory = $true)] [long] $Counter,
        [ValidateSet(6, 8)] [int] $Digits = 6
    )

    $message = New-Object byte[] 8
    $c = $Counter
    for ($i = 7; $i -ge 0; $i--) {
        $message[$i] = [byte]($c -band 0xFF)
        $c = $c -shr 8
    }
    $hmac = New-Object System.Security.Cryptography.HMACSHA1 (, $Key)
    try { $hash = $hmac.ComputeHash($message) } finally { $hmac.Dispose() }

    $offset = $hash[$hash.Length - 1] -band 0x0F
    $binary = (([long]($hash[$offset] -band 0x7F)) -shl 24) -bor
              (([long]$hash[$offset + 1]) -shl 16) -bor
              (([long]$hash[$offset + 2]) -shl 8) -bor
              ([long]$hash[$offset + 3])
    $modulus = [long][math]::Pow(10, $Digits)
    return ($binary % $modulus).ToString(('D' + $Digits), [Globalization.CultureInfo]::InvariantCulture)
}

# RFC 6238: the HOTP value of floor(unixSeconds / period).
function Get-TotpValue {
    param(
        [Parameter(Mandatory = $true)] [byte[]] $Key,
        [Parameter(Mandatory = $true)] [long] $UnixSeconds,
        [int] $Period = 30,
        [ValidateSet(6, 8)] [int] $Digits = 6
    )
    return Get-HotpValue -Key $Key -Counter ([long][math]::Floor($UnixSeconds / $Period)) -Digits $Digits
}

# The second at which the code valid at $UnixSeconds stops being valid.
function Get-TotpStepEnd {
    param([Parameter(Mandatory = $true)] [long] $UnixSeconds, [int] $Period = 30)
    return ([long][math]::Floor($UnixSeconds / $Period) + 1) * $Period
}

# Reads an otpauth://totp/ URI into its key and parameters, and refuses every parameter this script
# cannot do: it makes HMAC-SHA1, 6 digits, 30 seconds. No error quotes the URI, which holds the secret.
function Read-OtpAuthUri {
    param([Parameter(Mandatory = $true)] [string] $Uri)

    $m = [regex]::Match($Uri, '^otpauth://([A-Za-z]+)/[^?]*\?(.*)$')
    if (-not $m.Success) { throw 'The TOTP entry is not an otpauth:// URI (the value is not shown).' }
    if ($m.Groups[1].Value -ne 'totp') { throw "The TOTP entry is an otpauth '$($m.Groups[1].Value)' URI; only 'totp' is supported." }

    $query = @{}
    foreach ($pair in ($m.Groups[2].Value -split '&')) {
        if (-not $pair) { continue }
        $kv = $pair -split '=', 2
        $name = [Uri]::UnescapeDataString($kv[0]).ToLowerInvariant()
        $value = ''
        if ($kv.Count -gt 1) { $value = [Uri]::UnescapeDataString($kv[1]) }
        $query[$name] = $value
    }

    $encoded = $query['secret']
    if ([string]::IsNullOrWhiteSpace($encoded)) { throw 'The TOTP URI carries no key.' }

    $algorithm = 'SHA1'
    if ($query.ContainsKey('algorithm') -and $query['algorithm']) { $algorithm = $query['algorithm'].ToUpperInvariant() }
    if ($algorithm -ne 'SHA1') { throw "The TOTP URI asks for algorithm '$algorithm'; this generator implements HMAC-SHA1 only and refuses rather than guesses." }

    $digits = 6
    if ($query.ContainsKey('digits') -and $query['digits']) { $digits = [int]$query['digits'] }
    if ($digits -ne 6) { throw "The TOTP URI asks for $digits digits; this generator makes 6-digit codes only." }

    $period = 30
    if ($query.ContainsKey('period') -and $query['period']) { $period = [int]$query['period'] }
    if ($period -ne 30) { throw "The TOTP URI asks for a $period-second period; this generator uses 30 seconds only." }

    $key = ConvertFrom-Base32 -Text $encoded
    if ($key.Length -lt 10) { throw "The TOTP key decodes to $($key.Length) byte(s); RFC 4226 requires at least 128 bits." }

    return [pscustomobject]@{ Key = $key; Algorithm = $algorithm; Digits = $digits; Period = $period; Issuer = $query['issuer'] }
}

# A SecureString as a plain string, for the one moment it is needed. The BSTR is zeroed at once; the
# string lives until the garbage collector takes it, which PowerShell cannot prevent.
function ConvertFrom-SecureStringInMemory {
    param([Parameter(Mandatory = $true)] [System.Security.SecureString] $Secure)
    $bstr = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($Secure)
    try { return [Runtime.InteropServices.Marshal]::PtrToStringBSTR($bstr) }
    finally { [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr) }
}

# Which credential file holds -Account. $Entries has one @{ File = <name>; Account = <its "account"
# field> } for each exchange-credentials*.json. Exactly one must match, whatever its case. An error
# names files, never a secret.
function Select-ExchangeCredentialFile {
    param([object[]] $Entries, [string] $Account)
    $all = @($Entries | Where-Object { $null -ne $_ })
    if ([string]::IsNullOrWhiteSpace($Account)) {
        $default = @($all | Where-Object { [string]::Equals([string]$_.File, 'exchange-credentials.json', [StringComparison]::OrdinalIgnoreCase) })
        if ($default.Count -ne 1) { throw 'No exchange-credentials.json: without -Account that is the file read. See the header of this script for its shape.' }
        return [string]$default[0].File
    }
    $matched = @($all | Where-Object { [string]::Equals(([string]$_.Account).Trim(), $Account.Trim(), [StringComparison]::OrdinalIgnoreCase) })
    if ($matched.Count -eq 0) {
        throw "No exchange-credentials*.json names the account '$Account' (read: $(@($all | ForEach-Object { $_.File }) -join ', ')). The maintainer stores it; see the header of this script for its shape."
    }
    if ($matched.Count -gt 1) {
        throw "More than one credential file names the account '$Account' ($(@($matched | ForEach-Object { $_.File }) -join ', ')) - refusing to choose between two passwords for one mailbox."
    }
    return [string]$matched[0].File
}

# -AddressOf: the "account" field of exactly the credential file named. The name must be a credential
# file's, so that nothing else in live-fixtures can be asked for, the live-test settings above all.
function Select-AccountAddress {
    param([object[]] $Entries, [string] $File)
    # Whatever its case, as Windows reads a file's name. The pattern keeps every other file out.
    if ($File -notmatch '^exchange-credentials(-[A-Za-z0-9-]+)?\.json$') { throw "'$File' is not an Exchange credential file's name (exchange-credentials.json or exchange-credentials-<name>.json)." }
    $own = @($Entries | Where-Object { $null -ne $_ -and [string]::Equals([string]$_.File, $File, [StringComparison]::OrdinalIgnoreCase) })
    if ($own.Count -ne 1) { throw "No $File among the Exchange credential files (read: $(@($Entries | ForEach-Object { $_.File }) -join ', ')). The maintainer stores it; see the header of this script for its shape." }
    if ([string]::IsNullOrWhiteSpace([string]$own[0].Account)) { throw "$File has no ""account"" field." }
    return ([string]$own[0].Account).Trim()
}

# The fields that a parsed credential file misses for what is asked of it: the account and the password
# always, the TOTP URI only for a code. Names only.
function Get-CredentialShapeProblems {
    param([object] $Json, [bool] $NeedTotp)
    $required = @('account', 'passwordDpapi')
    if ($NeedTotp) { $required += 'totpUriDpapi' }
    $missing = @()
    foreach ($field in $required) {
        if ($null -eq $Json -or -not ($Json.PSObject.Properties.Name -contains $field) -or [string]::IsNullOrWhiteSpace([string]$Json.$field)) { $missing += $field }
    }
    return , $missing
}

# Whether a parsed credential file carries a TOTP secret at all.
function Test-CredentialHasTotp {
    param([object] $Json)
    return ($null -ne $Json -and ($Json.PSObject.Properties.Name -contains 'totpUriDpapi') -and -not [string]::IsNullOrWhiteSpace([string]$Json.totpUriDpapi))
}

# =============================================================================================
# Self-test
# =============================================================================================
# The assertions and the other helpers the scripts share.
. (Join-Path $PSScriptRoot '..\guest\ScriptHelpers.ps1')

if ($SelfTest) {
    Write-Host "Get-ExchangeCredential.ps1 -SelfTest under PowerShell $($PSVersionTable.PSVersion). Reads no credential."
    Start-SelfTest
    $ascii = [Text.Encoding]::ASCII

    # RFC 4648 section 10.
    $base32Vectors = [ordered]@{ '' = ''; 'MY======' = 'f'; 'MZXQ====' = 'fo'; 'MZXW6===' = 'foo'; 'MZXW6YQ=' = 'foob'; 'MZXW6YTB' = 'fooba'; 'MZXW6YTBOI======' = 'foobar' }
    foreach ($k in $base32Vectors.Keys) {
        Assert-SelfTestEqual "base32 '$k'" $base32Vectors[$k] ($ascii.GetString((ConvertFrom-Base32 -Text $k)))
    }
    Assert-SelfTestEqual 'base32 lower case and spaces' 'foobar' ($ascii.GetString((ConvertFrom-Base32 -Text 'mzxw 6ytb oi')))
    Assert-SelfTestThrows 'base32 refuses a character outside the alphabet' { ConvertFrom-Base32 -Text 'MZXW1' } 'Not a base32 character'

    # RFC 4226 appendix D: the 20-byte ASCII key "12345678901234567890", counters 0 to 9.
    $rfcKey = $ascii.GetBytes('12345678901234567890')
    $hotp = @('755224', '287082', '359152', '969429', '338314', '254676', '287922', '162583', '399871', '520489')
    for ($i = 0; $i -lt $hotp.Count; $i++) { Assert-SelfTestEqual "RFC 4226 HOTP counter $i" $hotp[$i] (Get-HotpValue -Key $rfcKey -Counter $i) }

    # RFC 6238 appendix B, the SHA1 rows: eight digits as published, and the six digits the same
    # truncation gives.
    $totp = [ordered]@{ '59' = '94287082'; '1111111109' = '07081804'; '1111111111' = '14050471'; '1234567890' = '89005924'; '2000000000' = '69279037'; '20000000000' = '65353130' }
    foreach ($t in $totp.Keys) {
        Assert-SelfTestEqual "RFC 6238 TOTP T=$t, 8 digits" $totp[$t] (Get-TotpValue -Key $rfcKey -UnixSeconds ([long]$t) -Digits 8)
        Assert-SelfTestEqual "RFC 6238 TOTP T=$t, 6 digits" $totp[$t].Substring(2) (Get-TotpValue -Key $rfcKey -UnixSeconds ([long]$t))
    }
    Assert-SelfTestEqual 'step end at T=59' 60 (Get-TotpStepEnd -UnixSeconds 59)
    Assert-SelfTestEqual 'step end at T=60' 90 (Get-TotpStepEnd -UnixSeconds 60)

    # The URI: built from parts, with the RFC key, never a real one.
    $rfcKeyBase32 = 'GEZDGNBVGY3TQOJQGEZDGNBVGY3TQOJQ'
    Assert-SelfTestEqual 'the RFC key in base32 decodes to the RFC key' '12345678901234567890' ($ascii.GetString((ConvertFrom-Base32 -Text $rfcKeyBase32)))
    $keyParam = '{0}={1}' -f 'secret', $rfcKeyBase32
    $uri = 'otpauth://totp/Example:someone%40example.invalid?' + $keyParam + '&issuer=Example'
    $parsed = Read-OtpAuthUri -Uri $uri
    Assert-SelfTestEqual 'URI: defaults are SHA1, 6 digits, 30 s' 'SHA1/6/30' ("$($parsed.Algorithm)/$($parsed.Digits)/$($parsed.Period)")
    Assert-SelfTestEqual 'URI: the issuer is read' 'Example' $parsed.Issuer
    Assert-SelfTestEqual 'URI: the code at T=59 is the RFC one' '287082' (Get-TotpValue -Key $parsed.Key -UnixSeconds 59)
    Assert-SelfTestEqual 'URI: explicit SHA1/6/30 is accepted' 'SHA1' ((Read-OtpAuthUri -Uri ($uri + '&algorithm=sha1&digits=6&period=30')).Algorithm)
    Assert-SelfTestThrows 'URI: SHA256 is refused' { Read-OtpAuthUri -Uri ($uri + '&algorithm=SHA256') } 'HMAC-SHA1 only'
    Assert-SelfTestThrows 'URI: 8 digits are refused' { Read-OtpAuthUri -Uri ($uri + '&digits=8') } '6-digit codes only'
    Assert-SelfTestThrows 'URI: a 60 s period is refused' { Read-OtpAuthUri -Uri ($uri + '&period=60') } '30 seconds only'
    Assert-SelfTestThrows 'URI: hotp is refused' { Read-OtpAuthUri -Uri ($uri -replace '^otpauth://totp/', 'otpauth://hotp/') } 'only ''totp'''
    Assert-SelfTestThrows 'URI: no key is refused' { Read-OtpAuthUri -Uri 'otpauth://totp/Example:x?issuer=Example' } 'carries no key'
    Assert-SelfTestThrows 'URI: a short key is refused' { Read-OtpAuthUri -Uri ('otpauth://totp/x?' + ('{0}={1}' -f 'secret', 'MZXW6YTB')) } 'at least 128 bits'
    Assert-SelfTestThrows 'URI: not a URI at all is refused, without quoting it' { Read-OtpAuthUri -Uri 'GEZDGNBVGY3TQOJQ' } 'not shown'

    # Which file, by account. No file is read.
    $entries = @(
        [pscustomobject]@{ File = 'exchange-credentials.json'; Account = 'mailbox@example.invalid' },
        [pscustomobject]@{ File = 'exchange-credentials-test.json'; Account = 'Test-Box@example.invalid' }
    )
    Assert-SelfTestEqual 'no -Account reads the original file' 'exchange-credentials.json' (Select-ExchangeCredentialFile -Entries $entries -Account '')
    Assert-SelfTestEqual '-Account picks the file naming it' 'exchange-credentials-test.json' (Select-ExchangeCredentialFile -Entries $entries -Account 'test-box@example.invalid')
    Assert-SelfTestEqual '-Account picks the original file by its account too' 'exchange-credentials.json' (Select-ExchangeCredentialFile -Entries $entries -Account 'MAILBOX@example.invalid')
    Assert-SelfTestThrows '-Account naming no file is refused' { Select-ExchangeCredentialFile -Entries $entries -Account 'nobody@example.invalid' } 'names the account'
    Assert-SelfTestThrows 'two files naming one account are refused' { Select-ExchangeCredentialFile -Entries ($entries + [pscustomobject]@{ File = 'exchange-credentials-copy.json'; Account = 'mailbox@example.invalid' }) -Account 'mailbox@example.invalid' } 'refusing to choose'
    Assert-SelfTestThrows 'no original file and no -Account is refused' { Select-ExchangeCredentialFile -Entries @($entries[1]) -Account '' } 'without -Account'

    # -AddressOf: the account field of exactly the file named, and only of a credential file.
    Assert-SelfTestEqual '-AddressOf gives the account the file names' 'Test-Box@example.invalid' (Select-AccountAddress -Entries $entries -File 'exchange-credentials-test.json')
    Assert-SelfTestEqual '-AddressOf ignores the case of the file name' 'mailbox@example.invalid' (Select-AccountAddress -Entries $entries -File 'Exchange-Credentials.json')
    Assert-SelfTestThrows '-AddressOf refuses a file that is not there' { Select-AccountAddress -Entries $entries -File 'exchange-credentials-other.json' } 'No exchange-credentials-other.json'
    Assert-SelfTestThrows '-AddressOf refuses any other file of live-fixtures' { Select-AccountAddress -Entries $entries -File 'live-test-settings.json' } 'is not an Exchange credential file'
    Assert-SelfTestThrows '-AddressOf refuses a path' { Select-AccountAddress -Entries $entries -File '..\exchange-credentials.json' } 'is not an Exchange credential file'
    Assert-SelfTestThrows '-AddressOf refuses a file without an account' { Select-AccountAddress -Entries @([pscustomobject]@{ File = 'exchange-credentials.json'; Account = '' }) -File 'exchange-credentials.json' } 'has no "account" field'

    # The shape: the TOTP URI is required only for a code.
    $noTotp = [pscustomobject]@{ account = 'a@example.invalid'; passwordDpapi = 'x'; totpUriDpapi = '' }
    $withTotp = [pscustomobject]@{ account = 'a@example.invalid'; passwordDpapi = 'x'; totpUriDpapi = 'y' }
    Assert-SelfTestEqual 'a password-only file is complete for a sign-in' 0 (Get-CredentialShapeProblems -Json $noTotp -NeedTotp $false).Count
    Assert-SelfTestEqual 'but not for a code' 'totpUriDpapi' ((Get-CredentialShapeProblems -Json $noTotp -NeedTotp $true) -join ',')
    Assert-SelfTestEqual 'a file without a password is incomplete' 'passwordDpapi' ((Get-CredentialShapeProblems -Json ([pscustomobject]@{ account = 'a@example.invalid' }) -NeedTotp $false) -join ',')
    Assert-SelfTestEqual 'an empty TOTP field is no TOTP' $false (Test-CredentialHasTotp -Json $noTotp)
    Assert-SelfTestEqual 'an absent TOTP field is no TOTP' $false (Test-CredentialHasTotp -Json ([pscustomobject]@{ account = 'a@example.invalid'; passwordDpapi = 'x' }))
    Assert-SelfTestEqual 'a filled TOTP field is a TOTP' $true (Test-CredentialHasTotp -Json $withTotp)

    # SecureString round trip, in memory.
    $ss = New-Object System.Security.SecureString
    foreach ($ch in 'abc'.ToCharArray()) { $ss.AppendChar($ch) }
    Assert-SelfTestEqual 'SecureString reads back in memory' 'abc' (ConvertFrom-SecureStringInMemory -Secure $ss)

    exit (Complete-SelfTest)
}

# =============================================================================================
# The credential
# =============================================================================================

# ConvertTo-SecureString comes from the Security module, and Windows PowerShell 5.1 started from
# PowerShell 7 cannot load 7's copy of it. This loads the shell's own.
. (Join-Path $PSScriptRoot 'OwnEditionModules.ps1')

$fixtures = Join-Path $RepoRoot 'McpServer\OutlookAI.McpServer.Tests\live-fixtures'
$candidates = @(Get-ChildItem -LiteralPath $fixtures -Filter 'exchange-credentials*.json' -File -ErrorAction SilentlyContinue)
if ($candidates.Count -eq 0) {
    throw @"
No Exchange credential in:
    $fixtures
That directory is gitignored and machine-local, so a fresh clone or a worktree never has it - pass
-RepoRoot <the main checkout>. The maintainer stores it; see the header of this script for its shape.
"@
}

# Only the account field is read to choose; every secret stays encrypted until the file is chosen.
$entries = foreach ($candidate in $candidates) {
    $accountField = ''
    try { $accountField = [string](Get-Content -LiteralPath $candidate.FullName -Raw | ConvertFrom-Json).account } catch { $accountField = '' }
    [pscustomobject]@{ File = $candidate.Name; Account = $accountField }
}
if ($PSCmdlet.ParameterSetName -eq 'Address') { return (Select-AccountAddress -Entries @($entries) -File $AddressOf) }
$fileName = Select-ExchangeCredentialFile -Entries @($entries) -Account $Account
$path = Join-Path $fixtures $fileName

$json = Get-Content -LiteralPath $path -Raw | ConvertFrom-Json
if ($TotpCode -and -not (Test-CredentialHasTotp -Json $json)) {
    throw "NO TOTP SECRET for '$($json.account)' in $fileName - nothing here can make a verification code for it. If Microsoft asks for one, the maintainer completes that step (Testbed/README.md section 1d)."
}
$missing = Get-CredentialShapeProblems -Json $json -NeedTotp ([bool]$TotpCode)
if ($missing.Count -gt 0) {
    throw ("$fileName is missing '" + ($missing -join "', '") + "'. See the header of $PSCommandPath.")
}

function ConvertFrom-DpapiField {
    param([string] $Name, [string] $Blob)
    try { return (ConvertTo-SecureString -String $Blob) }
    catch {
        throw ("$fileName's '$Name' does not decrypt for this Windows user on this machine. DPAPI " +
            "in the CurrentUser scope opens only for the user who stored it, where it was stored - the maintainer " +
            "stores it again (the value is not shown).")
    }
}

if ($TotpCode) {
    $uriSecure = ConvertFrom-DpapiField -Name 'totpUriDpapi' -Blob $json.totpUriDpapi
    $parsed = Read-OtpAuthUri -Uri (ConvertFrom-SecureStringInMemory -Secure $uriSecure)
    try {
        $now = [DateTimeOffset]::UtcNow.ToUnixTimeSeconds()
        $end = Get-TotpStepEnd -UnixSeconds $now -Period $parsed.Period
        if (($end - $now) -lt $MinimumValiditySeconds) {
            # Too close to its end to be typed and sent in time: wait for the next.
            Start-Sleep -Seconds ([int]($end - $now) + 1)
            $now = [DateTimeOffset]::UtcNow.ToUnixTimeSeconds()
            $end = Get-TotpStepEnd -UnixSeconds $now -Period $parsed.Period
        }
        $code = Get-TotpValue -Key $parsed.Key -UnixSeconds $now -Period $parsed.Period -Digits $parsed.Digits
    }
    finally {
        [Array]::Clear($parsed.Key, 0, $parsed.Key.Length)
    }
    return [pscustomobject]@{
        Code          = $code
        ValidUntilUtc = [DateTimeOffset]::FromUnixTimeSeconds($end).UtcDateTime
    }
}

# The account is shown because a wrong account otherwise looks like a wrong password.
Write-Verbose "Exchange credential loaded for '$($json.account)'."
return [pscustomobject]@{
    Account  = [string]$json.account
    Password = (ConvertFrom-DpapiField -Name 'passwordDpapi' -Blob $json.passwordDpapi)
    HasTotp  = (Test-CredentialHasTotp -Json $json)
}
