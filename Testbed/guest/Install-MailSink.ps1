# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    Installs Inbucket as a test guest's mail server on 127.0.0.1, starts it with the guest, and proves that a
    mail sent over SMTP comes back over POP3.

.DESCRIPTION
    For a test guest only, in an elevated session. It refuses another user than -ExpectedUser, and a computer
    whose name does not start with -ExpectedComputerNamePrefix.

    Some live tests send a mail and need it back in the test mailbox's Inbox, and a guest has no network. So
    the guest gets a mail server of its own, the sink, which accepts what Outlook sends and hands it back.

    Why Inbucket: its POP3 takes any password, also an empty one, and a login sees only the mailbox that its
    user name names. Mailpit 1.31.2 and smtp4dev 3.15.0 refuse an empty password and show every mail to every
    login, so the Outlook account that polls first would take the other account's mail.

    Outlook itself asks for a password before it connects when it has none stored.
    Testbed/guest/New-TierProfile.ps1 -StoreSinkPassword stores one; any value will do.

    Why a scheduled task and not a service: inbucket.exe does not talk to the Service Control Manager, so as a
    service it fails with a start timeout. It reads its settings from environment variables only, and a task
    cannot set those. So the task runs a generated run-sink.cmd, as SYSTEM, in session 0, at every start of the
    guest and before Outlook.

    What it needs:

      * for -Execute and -Uninstall, that Outlook is closed. It never ends Outlook itself;
      * the package at -PackagePath, which Testbed/host/Get-TestbedMedia.ps1 fetches on the host and
        Testbed/host/Copy-ToGuest.ps1 brings to the guest;
      * the package's SHA-256 from Testbed/MEDIA.md;
      * the three ports free on 127.0.0.1 and outside Windows' reserved port ranges. In a reserved range nothing
        listens, and a program still cannot bind.

    -Execute again stops the sink, keeps the unpacked program unless -Force is given, writes the launcher and
    the task anew, starts the sink and does what -Verify does.

    -Verify speaks SMTP and POP3 itself. It writes to and deletes from two mailboxes of its own, which no Outlook
    account reads, so it may run while Outlook runs. The accounts' mailboxes are opened only to count what waits
    in them. It checks that:

      * the task is registered for SYSTEM, at startup, without a time limit;
      * the launcher is, byte for byte, what these parameters give;
      * the sink runs from the install root, and its three ports listen on 127.0.0.1 only;
      * POP3 accepts an empty password, no password and any other one;
      * a mail comes back whole: its subject, lines that begin with a dot, and an attachment;
      * TOP works;
      * one mailbox does not see another's mail;
      * message numbers stay fixed after a DELE, and nothing is deleted before QUIT;
      * after a restart nothing deleted comes back and no message id is used again. While Outlook runs this check
        is skipped, and says so.

    The probe mails carry the tag of the live tests, so that their sweep would find one that ever reached a
    store.

    Inbucket writes its log through a buffer of 4 KB: a line can take minutes to show, and a restart loses what
    the buffer held.

.PARAMETER PackagePath
    The staged release zip on the guest. It is never downloaded here.

.PARAMETER ExpectedSha256
    The package's SHA-256, from Testbed/MEDIA.md. -Execute needs it and has no default for it.

.PARAMETER InstallRoot
    Where the program, the launcher, the mail store and the sink's log go. No spaces: it goes into a command
    line, and into a setting that gives ':' and ',' a meaning.

.PARAMETER TaskName
    The scheduled task that starts the sink.

.PARAMETER SmtpPort
    The port for sending. It must equal SMTPPort in the tier profile and mailSink.submitPort in the live-test
    settings.

.PARAMETER Pop3Port
    The port for collecting. It must equal POP3Port in the tier profile and mailSink.retrievePort in the
    live-test settings.

.PARAMETER WebPort
    Inbucket's web page, which cannot be switched off. No test uses it; it is for a person who wants to see
    what the sink holds.

.PARAMETER LogLevel
    Inbucket's own log level. 'debug' logs every POP3 command an account sends, its password included, which
    shows whether Outlook logs in.

.PARAMETER ProbeAddress
    The address -Verify sends to. Its mailbox, and a second one derived from it, are the only mailboxes this
    script deletes from. Refused when it shares a mailbox with an -AccountAddress.

.PARAMETER AccountAddress
    The addresses of the Outlook accounts that use the sink. -Verify says what waits for them and deletes
    nothing there.

.PARAMETER ExpectedUser
    The users this runs for. The default is the guard: do not widen it.

.PARAMETER ExpectedComputerNamePrefix
    What the computer's name must start with. Testbed/host/New-AnswerFile.ps1 names the guests OAI-*.

.PARAMETER LogPath
    This script's log. It is outside -InstallRoot, so that -Uninstall leaves it.

.PARAMETER Execute
    Install, or with -Uninstall take out. Without it the script says what it would do and changes nothing.

.PARAMETER Verify
    Run the checks only. It writes its log and its probe mails, and removes those mails again.

.PARAMETER Uninstall
    Stop the sink, remove the task and delete the install root. Needs -Execute.

.PARAMETER Force
    Let -Execute unpack the program again when it is there already.

.PARAMETER SelfTest
    Check this script's own decisions on made-up input: no socket, no process, no file, no registry.

.EXAMPLE
    .\Install-MailSink.ps1

    Says what it would do.

.EXAMPLE
    .\Install-MailSink.ps1 -ExpectedSha256 <hash from Testbed/MEDIA.md> -Execute

.EXAMPLE
    .\Install-MailSink.ps1 -Verify

.EXAMPLE
    .\Install-MailSink.ps1 -Uninstall -Execute
#>
[CmdletBinding()]
param(
    [string]   $PackagePath                = 'C:\OutlookAI-Q5\media\inbucket_3.1.1_windows_amd64.zip',
    [string]   $ExpectedSha256,
    [string]   $InstallRoot                = 'C:\OutlookAI-Sink',
    [string]   $TaskName                   = 'OutlookAI-MailSink',
    [int]      $SmtpPort                   = 25,
    [int]      $Pop3Port                   = 110,
    [int]      $WebPort                    = 9000,
    [ValidateSet('debug', 'info', 'warn', 'error')] [string] $LogLevel = 'info',
    [string]   $ProbeAddress               = 'outlookai-sink-probe@vm.invalid',
    [string[]] $AccountAddress             = @('tier@vm.invalid', 'identity@vm.invalid'),
    [string[]] $ExpectedUser               = @('vmadmin'),
    [string]   $ExpectedComputerNamePrefix = 'OAI-',
    [string]   $LogPath                    = 'C:\OutlookAI-Q5\install-mail-sink.log',
    [switch]   $Execute,
    [switch]   $Verify,
    [switch]   $Uninstall,
    [switch]   $Force,
    [switch]   $SelfTest
)

$ErrorActionPreference = 'Stop'
if (Test-Path Variable:\PSNativeCommandUseErrorActionPreference) {
    $PSNativeCommandUseErrorActionPreference = $false
}

# Taken here: inside a function $PSBoundParameters holds that function's own parameters.
$ScriptBoundParameters = $PSBoundParameters

# ---- What this script writes, runs and checks for ----

# Not a parameter: reachable at any other address, the sink is an open relay on a test VM.
$SinkHost = '127.0.0.1'

# The live tests' tag, which their sweep looks for.
$ProbeSubjectTag = '[OutlookAI-McpTest]'

# Not a secret: the sink accepts any password.
$NonEmptyPassValue = 'any-value'

$ExeName          = 'inbucket.exe'
$LauncherName     = 'run-sink.cmd'
$StoreDirName     = 'store'
$SinkLogName      = 'inbucket.log'
$LuaScriptName    = 'inbucket.lua'
$CmdExe           = Join-Path $env:SystemRoot 'System32\cmd.exe'

# A connect or a read on loopback that takes this long is not going to finish.
$SocketTimeoutMs = 10000

# The live tests wait minutes for a mail, and that covers Outlook as well. A sink that needs longer than this on
# loopback is broken.
$RoundTripBudgetSeconds = 30

$ListenerWaitSeconds = 30

# "Not installed" and "installed and wrong" need different repairs, so they are two verdicts.
$VerdictReady  = 'SINK-READY'
$VerdictAbsent = 'SINK-ABSENT'
$VerdictBroken = 'BROKEN'

$script:Failures = @()
$script:SeenIds  = @()
$script:LogReady = $false

# ---- Pure decisions, from their arguments alone. -SelfTest drives them. ----

<#
    Inbucket's mailbox for an address, when mailboxes are named by local part: the local part, in lower case, cut
    at the first '+'. Inbucket takes a POP3 user name as the mailbox name without changing it, so an account's
    POP3 user name must be exactly what this returns for its address.
#>
function Get-InbucketMailboxName {
    param([Parameter(Mandatory = $true)] [string] $Address)

    $at = $Address.LastIndexOf([char] '@')
    if ($at -lt 0) { throw "'$Address' is not an address: it has no '@'." }
    $local = $Address.Substring(0, $at)
    if ($local.Length -eq 0) { throw "'$Address' has an empty local part." }

    $name = $local.ToLowerInvariant()
    foreach ($c in $name.ToCharArray()) {
        $ok = ($c -ge [char]'a' -and $c -le [char]'z') -or ($c -ge [char]'0' -and $c -le [char]'9') -or
              ("!#$%&'*+-=/?^_``.{|}~".IndexOf($c) -ge 0)
        if (-not $ok) { throw "'$Address' carries a character Inbucket refuses in a mailbox name: '$c'." }
    }
    $plus = $name.IndexOf('+')
    if ($plus -ge 0) { $name = $name.Substring(0, $plus) }
    if ($name.Length -eq 0) { throw "'$Address' names an empty mailbox once its +tag is removed." }
    return $name
}

# The second mailbox of the probe, which shows that one mailbox does not see another's mail. Not a '+' suffix:
# the naming rule above cuts that off again.
function Get-IsolationAddress {
    param([Parameter(Mandatory = $true)] [string] $Address)
    $at = $Address.LastIndexOf([char] '@')
    if ($at -lt 1) { throw "'$Address' is not an address." }
    return $Address.Substring(0, $at) + '-isolation' + $Address.Substring($at)
}

# In a mailbox that an Outlook account reads, a probe mail would be downloaded into a real store, and a probe's
# DELE would take that account's mail.
function Get-ProbeMailboxProblem {
    param([string] $Probe, [string[]] $Accounts)

    try {
        $probeBox = Get-InbucketMailboxName -Address $Probe
        $isolationBox = Get-InbucketMailboxName -Address (Get-IsolationAddress -Address $Probe)
    }
    catch { return "The probe address is unusable: $($_.Exception.Message)" }

    foreach ($account in @($Accounts)) {
        if (-not $account) { continue }
        $accountBox = $null
        try { $accountBox = Get-InbucketMailboxName -Address $account }
        catch { return "The account address is unusable: $($_.Exception.Message)" }
        if ($accountBox -ceq $probeBox) {
            return "The probe address '$Probe' lands in mailbox '$probeBox', which is the mailbox of account '$account'. A probe there would be downloaded into that account's store, and its cleanup would delete that account's mail."
        }
        if ($accountBox -ceq $isolationBox) {
            return "The probe's isolation mailbox '$isolationBox' is the mailbox of account '$account'. Choose another -ProbeAddress."
        }
    }
    return $null
}

# The one gate before DELE: an account's mail is not this script's to delete.
function Assert-ProbeMailboxForDelete {
    param([string] $Mailbox, [string[]] $ProbeMailboxes)
    foreach ($p in @($ProbeMailboxes)) {
        if ($p -and ($Mailbox -ceq $p)) { return }
    }
    throw "REFUSING to DELE in mailbox '$Mailbox': only the probe mailboxes ($(@($ProbeMailboxes) -join ', ')) may ever be emptied by this script."
}

# Inbucket separates the keys and values of its storage setting with ':' and ',', and reads a '$' as the drive's
# colon.
function ConvertTo-InbucketStoragePath {
    param([Parameter(Mandatory = $true)] [string] $Path)
    if ($Path -notmatch '^[A-Za-z]:\\') { throw "'$Path' is not an absolute drive path." }
    if ($Path.Contains(',') -or $Path.Contains('$')) { throw "'$Path' contains ',' or '$', which Inbucket's storage setting cannot carry." }
    return $Path.Substring(0, 1) + '$' + $Path.Substring(2)
}

# What cmd.exe would interpret instead of passing on. In the launcher such a value would mean something else.
function Get-CmdUnsafeReason {
    param([string] $Value)
    if ($null -eq $Value) { return 'it is null' }
    foreach ($c in @('%', '^', '&', '|', '<', '>', '"', '!', "`r", "`n")) {
        if ($Value.Contains($c)) {
            $shown = $c
            if ($c -eq "`r") { $shown = 'CR' }
            if ($c -eq "`n") { $shown = 'LF' }
            return "it contains '$shown', which cmd.exe interprets"
        }
    }
    return $null
}

# -Uninstall deletes the install root with everything in it, and the path goes into a command line.
function Get-InstallRootProblem {
    param([string] $Path)
    if (-not $Path) { return 'it is empty' }
    if ($Path -notmatch '^[A-Za-z]:\\[^\\]+') { return 'it must be an absolute path at least one directory below a drive root (no UNC, no relative path)' }
    if ($Path -match '\s') { return 'it contains whitespace, and it goes into a command line' }
    $trimmed = $Path.TrimEnd('\')
    $forbidden = @('Windows', 'Program Files', 'Program Files (x86)', 'ProgramData', 'Users', 'System Volume Information')
    foreach ($f in $forbidden) {
        $root = $trimmed.Substring(0, 3) + $f
        if ([string]::Equals($trimmed, $root, [System.StringComparison]::OrdinalIgnoreCase)) { return "it is the system directory '$root'" }
        if ($trimmed.StartsWith($root + '\', [System.StringComparison]::OrdinalIgnoreCase)) { return "it is inside the system directory '$root'" }
    }
    $unsafe = Get-CmdUnsafeReason -Value $Path
    if ($unsafe) { return $unsafe }
    return $null
}

<#
    What the launcher sets, each with its reason. Inbucket reads its settings from INBUCKET_* variables and from
    nowhere else.
#>
function Get-SinkEnvironment {
    param([string] $Root, [int] $Smtp, [int] $Pop3, [int] $Web, [string] $Level)

    $store = ConvertTo-InbucketStoragePath -Path (Join-Path $Root $StoreDirName)
    return @(
        [pscustomobject]@{ Name = 'INBUCKET_LOGLEVEL';                Value = $Level;                 Why = 'debug logs every POP3 command line an account sends, PASS included, which shows whether Outlook logs in.' }
        [pscustomobject]@{ Name = 'INBUCKET_MAILBOXNAMING';           Value = 'local';                Why = 'A message for NAME@anything is filed under mailbox "name", and POP3 USER name reads exactly that. This is what stops two accounts taking each other''s mail.' }
        [pscustomobject]@{ Name = 'INBUCKET_SMTP_ADDR';               Value = "${SinkHost}:$Smtp";    Why = 'Submission. Loopback only: any other address is an open relay on a test VM.' }
        [pscustomobject]@{ Name = 'INBUCKET_POP3_ADDR';               Value = "${SinkHost}:$Pop3";    Why = 'Retrieval. Loopback only.' }
        [pscustomobject]@{ Name = 'INBUCKET_WEB_ADDR';                Value = "${SinkHost}:$Web";     Why = 'Web UI and REST API. It cannot be switched off, so it is confined to loopback. Nothing under test uses it.' }
        [pscustomobject]@{ Name = 'INBUCKET_SMTP_TLSENABLED';         Value = 'false';                Why = 'The tier profile sets SMTPUseSSL=0. The default, written down.' }
        [pscustomobject]@{ Name = 'INBUCKET_POP3_TLSENABLED';         Value = 'false';                Why = 'The tier profile sets POP3UseSSL=0; with this false the capability list offers no STLS.' }
        [pscustomobject]@{ Name = 'INBUCKET_STORAGE_TYPE';            Value = 'file';                 Why = 'Survives a restart, and its message ids are timestamps - the memory store numbers from 1 again after every restart, which would reuse UIDLs.' }
        [pscustomobject]@{ Name = 'INBUCKET_STORAGE_PARAMS';          Value = "path:$store";          Why = 'Where the file store lives. The $ stands for the drive colon; this setting reserves ":" to separate key from value.' }
        [pscustomobject]@{ Name = 'INBUCKET_STORAGE_RETENTIONPERIOD'; Value = '24h';                  Why = 'Mail nobody collected is purged after a day, so a failed run cannot leave residue in the sink for good. The default, written down.' }
        [pscustomobject]@{ Name = 'INBUCKET_STORAGE_MAILBOXMSGCAP';   Value = '500';                  Why = 'Past this the oldest message in a mailbox is dropped silently. The default, written down; a live run sends far fewer.' }
    )
}

<#
    The launcher that the scheduled task runs. cmd.exe reads it, so: ASCII, CRLF and no BOM. -Verify renders it
    again and fails on any difference.
#>
function ConvertTo-LauncherText {
    param(
        [Parameter(Mandatory = $true)] [string] $ExePath,
        [Parameter(Mandatory = $true)] [string] $AppDir,
        [Parameter(Mandatory = $true)] [string] $SinkLogPath,
        [Parameter(Mandatory = $true)] $Environment
    )

    foreach ($pair in @(@('the exe path', $ExePath), @('the app directory', $AppDir), @('the sink log path', $SinkLogPath))) {
        $why = Get-CmdUnsafeReason -Value $pair[1]
        if ($why) { throw "Refusing to write a launcher: $($pair[0]) '$($pair[1])' is unusable - $why." }
    }

    $lines = @(
        '@echo off'
        'rem WRITTEN BY Testbed/guest/Install-MailSink.ps1 -Execute. DO NOT EDIT BY HAND.'
        'rem -Verify re-renders this file and FAILS on any difference, so an edit here is reported'
        'rem as drift instead of quietly becoming the configuration. Change the script''s'
        'rem parameters and re-run -Execute.'
        'rem'
        'rem Inbucket takes its configuration from the environment and from nowhere else, and a'
        'rem scheduled task cannot set environment variables for what it starts: hence this file.'
        'setlocal'
    )
    foreach ($e in @($Environment)) {
        $why = Get-CmdUnsafeReason -Value ([string] $e.Value)
        if ($why) { throw "Refusing to write a launcher: $($e.Name) is unusable - $why." }
        $lines += ('set "{0}={1}"' -f $e.Name, $e.Value)
    }
    $lines += ('cd /d "{0}"' -f $AppDir)
    $lines += ('"{0}" -logfile "{1}"' -f $ExePath, $SinkLogPath)

    return (($lines -join "`r`n") + "`r`n")
}

<#
    The folder in the release zip that holds inbucket.exe. It is read from the zip's entries, and a package that
    is laid out otherwise is refused.
#>
function Get-ZipAppFolder {
    param([string[]] $EntryNames)

    $hits = @()
    foreach ($raw in @($EntryNames)) {
        if (-not $raw) { continue }
        $name = $raw.Replace('\', '/')
        $leaf = ($name -split '/')[-1]
        if ([string]::Equals($leaf, $ExeName, [System.StringComparison]::OrdinalIgnoreCase)) { $hits += $name }
    }
    if ($hits.Count -eq 0) { throw "The package holds no $ExeName. It is not the Inbucket Windows release." }
    if ($hits.Count -gt 1) { throw "The package holds $($hits.Count) copies of ${ExeName}: $($hits -join ', '). Refusing to guess which one runs." }

    $parts = $hits[0] -split '/'
    if ($parts.Count -eq 1) { return '' }
    if ($parts.Count -eq 2) { return $parts[0] }
    throw "$ExeName sits $($parts.Count - 1) folders deep in the package ($($hits[0])). The release puts it one folder deep; this is not that package."
}

function Get-VersionFromFolderName {
    param([string] $FolderName)
    $m = [regex]::Match([string] $FolderName, '^inbucket_(\d+\.\d+\.\d+)_windows_amd64$')
    if ($m.Success) { return $m.Groups[1].Value }
    return $null
}

function Get-Sha256Problem {
    param([string] $Expected, [string] $Actual)
    if ([string]::IsNullOrWhiteSpace($Expected)) {
        return '-ExpectedSha256 was not supplied. It is mandatory and has no default: take it from Testbed/MEDIA.md.'
    }
    $want = $Expected.Trim().Replace('-', '').ToUpperInvariant()
    if ($want -notmatch '^[0-9A-F]{64}$') { return "-ExpectedSha256 '$Expected' is not a SHA-256 (64 hex digits)." }
    $have = ([string] $Actual).Trim().ToUpperInvariant()
    if ($want -cne $have) { return "the package does not match its pin.`n  expected  $want`n  actual    $have" }
    return $null
}

# netsh prints "start end" per range, with a '*' behind a range that an administrator reserved.
#
# Every function here that returns a list returns its items, never `,$list`, and its callers write @(...) around
# the call. With `,$list` that @(...) would hold one item, the list itself, and an empty result would count as 1.
function Get-ExcludedPortRangeFromText {
    param([string[]] $Lines)
    foreach ($line in @($Lines)) {
        $m = [regex]::Match([string] $line, '^\s*(\d+)\s+(\d+)(\s+\*)?\s*$')
        if ($m.Success) {
            [pscustomobject]@{ Start = [int] $m.Groups[1].Value; End = [int] $m.Groups[2].Value }
        }
    }
}

function Test-PortInRange {
    param([int] $Port, $Ranges)
    foreach ($r in @($Ranges)) {
        if ($null -eq $r) { continue }
        if ($Port -ge $r.Start -and $Port -le $r.End) { return $true }
    }
    return $false
}

# In an SMTP reply a line that goes on has '-' in column 4, and the last line a space.
function ConvertFrom-SmtpReplyLines {
    param([string[]] $Lines)
    $all = @($Lines)
    $code = 0
    if ($all.Count -gt 0) {
        $last = [string] $all[$all.Count - 1]
        if ($last.Length -ge 3) { [void][int]::TryParse($last.Substring(0, 3), [ref] $code) }
    }
    return [pscustomobject]@{ Code = $code; Text = ($all -join ' | '); LineCount = $all.Count }
}

# RFC 5321 section 4.5.2: a line that begins with '.' is sent with one more.
function ConvertTo-DotStuffedLines {
    param([string[]] $Lines)
    foreach ($line in @($Lines)) {
        if ($line.StartsWith('.')) { '.' + $line } else { $line }
    }
}

# RFC 1939 section 3: a line that is exactly '.' ends the answer, and any other line that begins with '.' loses
# one. Terminated says whether that last line came: an answer that just stops has been cut off.
function ConvertFrom-DotStuffedLines {
    param([string[]] $Lines)
    $out = @()
    $terminated = $false
    foreach ($line in @($Lines)) {
        if ($line -ceq '.') { $terminated = $true; break }
        if ($line.StartsWith('.')) { $out += $line.Substring(1) } else { $out += $line }
    }
    return [pscustomobject]@{ Lines = $out; Terminated = $terminated }
}

function ConvertFrom-Pop3Stat {
    param([string] $Line)
    $m = [regex]::Match([string] $Line, '^\+OK\s+(\d+)\s+(\d+)')
    if (-not $m.Success) { return $null }
    return [pscustomobject]@{ Count = [int] $m.Groups[1].Value; Octets = [long] $m.Groups[2].Value }
}

function ConvertFrom-Pop3Uidl {
    param([string] $Line)
    $m = [regex]::Match([string] $Line, '^\+OK\s+(\d+)\s+(\S+)\s*$')
    if (-not $m.Success) { return $null }
    return [pscustomobject]@{ Number = [int] $m.Groups[1].Value; Id = $m.Groups[2].Value }
}

<#
    The probe mail holds what a POP3 path gets wrong. Its Date header is made with the invariant culture, because
    the guests use Dutch formats.
#>
function New-ProbeMessage {
    param([string] $Address, [string] $Marker, [datetime] $DateUtc)

    $subject = "$ProbeSubjectTag sink probe $Marker"
    $date = $DateUtc.ToString('ddd, dd MMM yyyy HH:mm:ss +0000', [System.Globalization.CultureInfo]::InvariantCulture)
    $boundary = "sinkprobe$Marker"
    $attachmentB64 = [Convert]::ToBase64String([System.Text.Encoding]::ASCII.GetBytes("OutlookAI sink probe attachment $Marker"))

    $lines = @(
        "From: <$Address>"
        "To: <$Address>"
        "Subject: $subject"
        "Date: $date"
        "Message-ID: <$Marker@vm.invalid>"
        'MIME-Version: 1.0'
        "Content-Type: multipart/mixed; boundary=`"$boundary`""
        ''
        "--$boundary"
        'Content-Type: text/plain; charset=us-ascii'
        ''
        # Exactly a dot. A path that does not undo the dot-stuffing ends the mail here.
        '.'
        # One dot at the start.
        '.leading period must survive'
        # Two dots at the start, which must come back as two.
        '..two leading periods must survive'
        "marker $Marker"
        ''
        "--$boundary"
        'Content-Type: application/octet-stream; name="probe.bin"'
        'Content-Transfer-Encoding: base64'
        'Content-Disposition: attachment; filename="probe.bin"'
        ''
        $attachmentB64
        ''
        "--$boundary--"
    )

    return [pscustomobject]@{
        Subject       = $subject
        Marker        = $Marker
        Lines         = $lines
        AttachmentB64 = $attachmentB64
        DateHeader    = "Date: $date"
    }
}

# What is wrong with the probe mail that came back. Empty when it came back whole.
function Get-ProbeBodyProblems {
    param($Message, [string[]] $Retrieved)

    $problems = @()
    $body = @($Retrieved)
    if (@($body | Where-Object { $_ -ceq ('Subject: ' + $Message.Subject) }).Count -ne 1) {
        $problems += 'the subject header did not come back exactly once'
    }
    $bare   = @($body | Where-Object { $_ -ceq '.' }).Count
    $single = @($body | Where-Object { $_ -ceq '.leading period must survive' }).Count
    $double = @($body | Where-Object { $_ -ceq '..two leading periods must survive' }).Count
    if ($bare -ne 1 -or $single -ne 1 -or $double -ne 1) {
        $problems += "dot-stuffing did not survive: bare-period lines=$bare, single-leading=$single, double-leading=$double (each must be 1)"
    }
    if (@($body | Where-Object { $_ -ceq ('marker ' + $Message.Marker) }).Count -ne 1) {
        $problems += 'the marker line after the dotted lines is missing - the body was cut short'
    }
    if (@($body | Where-Object { $_ -ceq $Message.AttachmentB64 }).Count -ne 1) {
        $problems += 'the base64 attachment part did not come back byte-identical'
    }
    return $problems
}

<#
    Each rule is one that a default gets wrong: Windows ends a task with the default time limit after three days,
    a task registered for a user runs only while that user is logged on and then opens a console window, and a
    logon trigger does not fire at a boot.
#>
function Get-TaskDefinitionProblems {
    param($Snapshot, [string] $LauncherPath)

    $problems = @()
    if ($null -eq $Snapshot -or -not $Snapshot.Exists) { return 'the scheduled task does not exist' }
    if (-not $Snapshot.Enabled) { $problems += 'the task is disabled, so the sink will not start with the guest' }

    $triggers = @($Snapshot.TriggerKinds)
    if ($triggers.Count -ne 1 -or $triggers[0] -cne 'MSFT_TaskBootTrigger') {
        $problems += "the task must have exactly one trigger, at startup; it has: $($triggers -join ', ')"
    }

    $system = @('SYSTEM', 'S-1-5-18', 'NT AUTHORITY\SYSTEM')
    $userOk = $false
    foreach ($s in $system) {
        if ([string]::Equals([string] $Snapshot.UserId, $s, [System.StringComparison]::OrdinalIgnoreCase)) { $userOk = $true }
    }
    if (-not $userOk) { $problems += "the task runs as '$($Snapshot.UserId)', not SYSTEM - it would start only with that user's logon, and draw a console window when it did" }

    $actionCount = [int] $Snapshot.ActionCount
    if ($actionCount -ne 1) { $problems += "the task must have exactly one action; it has $actionCount" }
    $exe = [string] $Snapshot.Execute
    if (-not $exe.EndsWith('\cmd.exe', [System.StringComparison]::OrdinalIgnoreCase)) { $problems += "the task runs '$exe', not cmd.exe" }
    $actionArguments = [string] $Snapshot.Arguments
    if ($LauncherPath -and ($actionArguments.IndexOf($LauncherPath, [System.StringComparison]::OrdinalIgnoreCase) -lt 0)) {
        $problems += "the task's arguments '$actionArguments' do not name the launcher $LauncherPath"
    }

    $limit = [string] $Snapshot.ExecutionTimeLimit
    if ($limit -and $limit -cne 'PT0S') {
        $problems += "the task has an execution time limit of $limit. Task Scheduler's default is three days (PT72H), after which it KILLS the sink; it must be PT0S"
    }
    if ([string] $Snapshot.MultipleInstances -cne 'IgnoreNew') {
        $problems += "MultipleInstances is '$($Snapshot.MultipleInstances)'; it must be IgnoreNew, or a second start races the first for the ports"
    }
    return $problems
}

<#
    -f uses the current culture, and on the guests, which use Dutch formats, 1.5 would print as "1,5" and 1234 as
    "1.234". Every number and date that this script prints goes through here.
#>
function Format-Invariant {
    param([string] $Format, [object[]] $Values)
    return [string]::Format([System.Globalization.CultureInfo]::InvariantCulture, $Format, $Values)
}

# ---- The log and the guards ----

function Write-SinkLog {
    param([string] $Text)
    Write-Host $Text
    if (-not $script:LogReady) { return }
    try { Add-Content -LiteralPath $LogPath -Value $Text -Encoding UTF8 } catch { }
}

function Pass {
    param([string] $What, [string] $Detail)
    $suffix = ''
    if ($Detail) { $suffix = " - $Detail" }
    Write-SinkLog ("  OK   {0}{1}" -f $What, $suffix)
}

function Fail {
    param([string] $What, [string] $Why)
    $script:Failures += "$What : $Why"
    Write-SinkLog ("  FAIL {0} - {1}" -f $What, $Why)
}

function Note {
    param([string] $Text)
    Write-SinkLog ("  NOTE $Text")
}

function Open-Log {
    $dir = Split-Path -Parent $LogPath
    if ($dir -and -not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    $script:LogReady = $true
    $given = @()
    foreach ($k in $ScriptBoundParameters.Keys) { $given += ('-' + $k) }
    Write-SinkLog ''
    Write-SinkLog (Format-Invariant 'Install-MailSink.ps1 - {0:yyyy-MM-dd HH:mm:ss} - {1} on {2} as {3}' @((Get-Date), ($given -join ' '), $env:COMPUTERNAME, $env:USERNAME))
}

# travels-alone: Testbed/README.md section 1 copies this one script to the guest on its own.
# Test-GuestIdentity and Assert-TestbedGuestIdentity are copies of those in ScriptHelpers.ps1;
# Tools/Checks/check-powershell-51.ps1 holds them equal.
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
This script registers a SYSTEM task that listens on the SMTP and POP3 ports and submits mail to
it. On the maintainer's workstation that would put an unauthenticated listener on port $SmtpPort
of a machine holding real mail. The testbed guests autologon as 'vmadmin' and are named 'OAI-*'
by Testbed/host/New-AnswerFile.ps1. If you built a guest differently, say so:

    -ExpectedUser <username> -ExpectedComputerNamePrefix <prefix>

Do not 'fix' this by widening either default. The defaults are the guard.
"@

# Test-IsElevated, Assert-Elevated and Assert-OutlookNotRunning are copies too.
function Test-IsElevated {
    $id = [System.Security.Principal.WindowsIdentity]::GetCurrent()
    $p = New-Object System.Security.Principal.WindowsPrincipal($id)
    return $p.IsInRole([System.Security.Principal.WindowsBuiltInRole]::Administrator)
}

function Assert-Elevated([string] $Why) {
    if (Test-IsElevated) { return }
    throw "REFUSING TO RUN: this session is not elevated.`n`n$Why"
}

function Assert-OutlookNotRunning([string] $Why) {
    $running = @(Get-Process -Name 'OUTLOOK' -ErrorAction SilentlyContinue)
    if ($running.Count -eq 0) { return }
    throw ("REFUSING TO RUN: OUTLOOK.EXE is running (pid {0}).`n`n{1}`n`nQuit Outlook gracefully and run this again. DO NOT taskkill it: mailbox-safety rule 7 forbids that outright." -f (($running | ForEach-Object { $_.Id }) -join ', '), $Why)
}

$ElevatedWhy = 'A SYSTEM task can only be registered, started and stopped by an administrator; asserted here rather than failing halfway with an access-denied that reads like a packaging fault.'

$OutlookRunningWhy = @"
Installing or removing the sink stops and starts its listeners, and a polling Outlook that finds
them gone turns a quiet send/receive into an error. (-Verify alone may run while Outlook is open:
it only uses mailboxes no account reads, and it skips its restart step.)
"@

function Test-OutlookRunning {
    return (@(Get-Process -Name 'OUTLOOK' -ErrorAction SilentlyContinue).Count -gt 0)
}

# ---- Reading the machine ----

<#
    Runs a native program and gives its output lines, its error lines and its exit code.

    Under Windows PowerShell 5.1 with $ErrorActionPreference = 'Stop', the first line that a native program
    writes to stderr ends the script, also with 2>$null, 2>&1 or *>. PowerShell 7 does not do that. So every
    native call here runs under 'Continue', and its exit code says whether it worked.
#>
function Invoke-NativeLines {
    param([Parameter(Mandatory = $true)] [string] $FilePath, [string[]] $Arguments = @())
    $saved = $ErrorActionPreference
    $ErrorActionPreference = 'Continue'
    $raw = @()
    $code = $null
    try {
        $raw = @(& $FilePath @Arguments 2>&1)
        $code = $LASTEXITCODE
    }
    catch {
        return [pscustomobject]@{ ExitCode = -1; Lines = @(); ErrorLines = @([string] $_.Exception.Message) }
    }
    finally {
        $ErrorActionPreference = $saved
    }
    $out = @()
    $err = @()
    foreach ($item in $raw) {
        if ($item -is [System.Management.Automation.ErrorRecord]) { $err += $item.ToString() }
        else { $out += [string] $item }
    }
    return [pscustomobject]@{ ExitCode = $code; Lines = $out; ErrorLines = $err }
}

# Readable is false when netsh gave no answer. That does not mean that nothing is reserved.
function Get-ExcludedPortRange {
    $r = Invoke-NativeLines -FilePath 'netsh.exe' -Arguments @('interface', 'ipv4', 'show', 'excludedportrange', 'protocol=tcp')
    if ($r.ExitCode -ne 0) { return [pscustomobject]@{ Readable = $false; Ranges = @() } }
    return [pscustomobject]@{ Readable = $true; Ranges = @(Get-ExcludedPortRangeFromText -Lines $r.Lines) }
}

# Which program listens on a port, and on which addresses: a listener on another address than 127.0.0.1 can be
# reached from outside the guest.
function Get-ListeningEndpoint {
    param([int] $Port)

    $conn = @()
    if (Get-Command Get-NetTCPConnection -ErrorAction SilentlyContinue) {
        $conn = @(Get-NetTCPConnection -State Listen -LocalPort $Port -ErrorAction SilentlyContinue |
                ForEach-Object { [pscustomobject]@{ LocalAddress = [string] $_.LocalAddress; OwningProcess = [int] $_.OwningProcess } })
    }
    else {
        foreach ($line in @((Invoke-NativeLines -FilePath 'netstat.exe' -Arguments @('-ano', '-p', 'tcp')).Lines)) {
            $m = [regex]::Match([string] $line, '^\s*TCP\s+(\S+):(\d+)\s+\S+\s+LISTENING\s+(\d+)\s*$')
            if ($m.Success -and [int] $m.Groups[2].Value -eq $Port) {
                $conn += [pscustomobject]@{ LocalAddress = $m.Groups[1].Value; OwningProcess = [int] $m.Groups[3].Value }
            }
        }
    }
    if ($conn.Count -eq 0) { return $null }

    $name = '(exited)'
    try { $name = (Get-Process -Id $conn[0].OwningProcess -ErrorAction Stop).ProcessName } catch { }
    return [pscustomobject]@{
        OwningProcess = [int] $conn[0].OwningProcess
        ProcessName   = $name
        AllAddresses  = @($conn | ForEach-Object { $_.LocalAddress })
        Pids          = @($conn | ForEach-Object { $_.OwningProcess } | Sort-Object -Unique)
    }
}

function Get-SinkLayout {
    # -Execute unpacks exactly one inbucket.exe, one folder below the install root.
    $root = $InstallRoot.TrimEnd('\')
    $exes = @()
    if (Test-Path -LiteralPath $root) {
        foreach ($dir in @(Get-ChildItem -LiteralPath $root -Directory -ErrorAction SilentlyContinue)) {
            $candidate = Join-Path $dir.FullName $ExeName
            if (Test-Path -LiteralPath $candidate -PathType Leaf) { $exes += $candidate }
        }
    }
    $exe = $null
    $appDir = $null
    if ($exes.Count -eq 1) {
        $exe = $exes[0]
        $appDir = Split-Path -Parent $exe
    }
    return [pscustomobject]@{
        Root         = $root
        Exe          = $exe
        AppDir       = $appDir
        ExeCount     = $exes.Count
        Launcher     = Join-Path $root $LauncherName
        Store        = Join-Path $root $StoreDirName
        SinkLog      = Join-Path $root $SinkLogName
    }
}

# When the sink started, against the guest's boot, and what to note about it. A guest that was resumed from its saved state
# after its clock had moved has a boot time that moved along, and the sink then seems to be older than the boot.
function Get-SinkStartFacts([double] $SecondsAfterBoot) {
    if ($SecondsAfterBoot -lt 0) {
        return [pscustomobject]@{ After = 'by the clock before the boot'; Note = 'whether it started with the guest cannot be told: the boot time moved with the clock when this guest was resumed from its saved state. A reboot followed by -Verify is what proves it.' }
    }
    $note = ''
    if ($SecondsAfterBoot -gt 300) { $note = 'it was started after boot (by -Execute or a restart). A reboot followed by -Verify is what proves it starts WITH the guest.' }
    return [pscustomobject]@{ After = (Format-Invariant '{0:N0} s after boot' @($SecondsAfterBoot)); Note = $note }
}

# inbucket.exe processes that run from -ExePath, or with -AnyUnderRoot from anywhere under the install root. A
# stop needs the second: an earlier install may have unpacked another version into another folder, and its process
# holds the same ports. Nothing outside the install root is ever matched.
function Get-SinkProcess {
    param([string] $ExePath, [switch] $AnyUnderRoot)
    $rootPrefix = $InstallRoot.TrimEnd('\') + '\'
    return @(Get-CimInstance -ClassName Win32_Process -Filter "Name='$ExeName'" -ErrorAction SilentlyContinue |
            Where-Object {
                $path = [string] $_.ExecutablePath
                if (-not $path) { $false }
                elseif ($AnyUnderRoot) { $path.StartsWith($rootPrefix, [System.StringComparison]::OrdinalIgnoreCase) }
                else { [bool] $ExePath -and [string]::Equals($path, $ExePath, [System.StringComparison]::OrdinalIgnoreCase) }
            })
}

function Get-TaskSnapshot {
    $t = Get-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue
    if ($null -eq $t) { return [pscustomobject]@{ Exists = $false } }
    $actions = @($t.Actions)
    $first = $null
    if ($actions.Count -gt 0) { $first = $actions[0] }
    return [pscustomobject]@{
        Exists             = $true
        State              = [string] $t.State
        Enabled            = [bool] $t.Settings.Enabled
        TriggerKinds       = @($t.Triggers | ForEach-Object { $_.CimClass.CimClassName })
        UserId             = [string] $t.Principal.UserId
        ActionCount        = $actions.Count
        Execute            = [string] $(if ($first) { $first.Execute } else { '' })
        Arguments          = [string] $(if ($first) { $first.Arguments } else { '' })
        ExecutionTimeLimit = [string] $t.Settings.ExecutionTimeLimit
        MultipleInstances  = [string] $t.Settings.MultipleInstances
    }
}

# ---- Starting and stopping, through the scheduled task, as the guest itself starts it ----

function Wait-SinkListeners {
    param([string] $ExePath)
    $waited = [System.Diagnostics.Stopwatch]::StartNew()
    while ($waited.Elapsed.TotalSeconds -lt $ListenerWaitSeconds) {
        $procs = @(Get-SinkProcess -ExePath $ExePath)
        if ($procs.Count -gt 0) {
            $pids = @($procs | ForEach-Object { [int] $_.ProcessId })
            $all = $true
            foreach ($port in @($SmtpPort, $Pop3Port, $WebPort)) {
                $ep = Get-ListeningEndpoint -Port $port
                if ($null -eq $ep -or -not ($pids -contains $ep.OwningProcess)) { $all = $false }
            }
            if ($all) { return $true }
        }
        Start-Sleep -Milliseconds 500
    }
    return $false
}

function Stop-Sink {
    $task = Get-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue
    if ($null -ne $task) { Stop-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue }

    # Ending the task ends cmd.exe, but not for certain the program it started.
    foreach ($p in @(Get-SinkProcess -AnyUnderRoot)) {
        Stop-Process -Id ([int] $p.ProcessId) -Force -ErrorAction SilentlyContinue
    }

    $waited = [System.Diagnostics.Stopwatch]::StartNew()
    while ($waited.Elapsed.TotalSeconds -lt $ListenerWaitSeconds) {
        $busy = $false
        if (@(Get-SinkProcess -AnyUnderRoot).Count -gt 0) { $busy = $true }
        $task = Get-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue
        if ($null -ne $task -and [string] $task.State -eq 'Running') { $busy = $true }
        if (-not $busy) { return $true }
        Start-Sleep -Milliseconds 500
    }
    return $false
}

function Start-Sink {
    param([string] $ExePath)
    Start-ScheduledTask -TaskName $TaskName
    return (Wait-SinkListeners -ExePath $ExePath)
}

# ---- SMTP and POP3 over a socket ----

function Connect-SinkSocket {
    param([int] $Port)
    $client = New-Object System.Net.Sockets.TcpClient
    try {
        $iar = $client.BeginConnect($SinkHost, $Port, $null, $null)
        if (-not $iar.AsyncWaitHandle.WaitOne($SocketTimeoutMs)) {
            throw "Nothing answered ${SinkHost}:$Port within $SocketTimeoutMs ms."
        }
        $client.EndConnect($iar)
    }
    catch {
        $client.Close()
        throw
    }
    $client.ReceiveTimeout = $SocketTimeoutMs
    $client.SendTimeout = $SocketTimeoutMs

    # Latin-1 maps every byte to one character and back, so that nothing is lost on the way.
    $encoding = [System.Text.Encoding]::GetEncoding(28591)
    $stream = $client.GetStream()
    $reader = New-Object System.IO.StreamReader($stream, $encoding)
    $writer = New-Object System.IO.StreamWriter($stream, $encoding)
    $writer.NewLine = "`r`n"
    $writer.AutoFlush = $true
    return [pscustomobject]@{ Client = $client; Reader = $reader; Writer = $writer }
}

function Close-SinkSocket {
    param($Socket)
    if ($null -eq $Socket) { return }
    try { $Socket.Writer.Dispose() } catch { }
    try { $Socket.Reader.Dispose() } catch { }
    try { $Socket.Client.Close() } catch { }
}

function Read-SmtpReply {
    param($Socket)
    $lines = @()
    for ($i = 0; $i -lt 50; $i++) {
        $line = $Socket.Reader.ReadLine()
        if ($null -eq $line) { throw 'The SMTP server closed the connection mid-reply.' }
        $lines += $line
        if ($line.Length -lt 4 -or $line[3] -ne '-') { break }
    }
    return (ConvertFrom-SmtpReplyLines -Lines $lines)
}

function Invoke-SmtpCommand {
    param($Socket, [string] $Command, [int] $ExpectCode)
    $Socket.Writer.WriteLine($Command)
    $reply = Read-SmtpReply -Socket $Socket
    if ($reply.Code -ne $ExpectCode) { throw "SMTP '$Command' expected $ExpectCode, got $($reply.Code): $($reply.Text)" }
    return $reply
}

function Read-Pop3Reply {
    param($Socket)
    $line = $Socket.Reader.ReadLine()
    if ($null -eq $line) { throw 'The POP3 server closed the connection mid-reply.' }
    return [pscustomobject]@{ Ok = $line.StartsWith('+OK'); Text = $line }
}

function Invoke-Pop3Command {
    param($Socket, [string] $Command, [switch] $AllowError)
    $Socket.Writer.WriteLine($Command)
    $reply = Read-Pop3Reply -Socket $Socket
    if (-not $reply.Ok -and -not $AllowError) { throw "POP3 '$Command' failed: $($reply.Text)" }
    return $reply
}

function Read-Pop3MultiLine {
    param($Socket)
    $raw = @()
    for ($i = 0; $i -lt 100000; $i++) {
        $line = $Socket.Reader.ReadLine()
        if ($null -eq $line) { break }
        $raw += $line
        if ($line -ceq '.') { break }
    }
    $decoded = ConvertFrom-DotStuffedLines -Lines $raw
    if (-not $decoded.Terminated) { throw 'The POP3 server ended a multi-line response without its terminating ".".' }
    return $decoded.Lines
}

# Throws on every unexpected reply: after half a submission there is nothing to go on with.
function Submit-ProbeMessage {
    param([string] $Address, $Message)
    $socket = $null
    try {
        $socket = Connect-SinkSocket -Port $SmtpPort
        $greeting = Read-SmtpReply -Socket $socket
        if ($greeting.Code -ne 220) { throw "The SMTP greeting was not 220: $($greeting.Text)" }
        [void](Invoke-SmtpCommand -Socket $socket -Command 'EHLO sink-probe.vm.invalid' -ExpectCode 250)
        [void](Invoke-SmtpCommand -Socket $socket -Command "MAIL FROM:<$Address>" -ExpectCode 250)
        [void](Invoke-SmtpCommand -Socket $socket -Command "RCPT TO:<$Address>" -ExpectCode 250)
        [void](Invoke-SmtpCommand -Socket $socket -Command 'DATA' -ExpectCode 354)
        foreach ($line in (ConvertTo-DotStuffedLines -Lines $Message.Lines)) { $socket.Writer.WriteLine($line) }
        $accepted = Invoke-SmtpCommand -Socket $socket -Command '.' -ExpectCode 250
        $socket.Writer.WriteLine('QUIT')
        return $accepted.Text
    }
    finally {
        Close-SinkSocket -Socket $socket
    }
}

<#
    Opens a POP3 session on one mailbox. A client without a stored password may send PASS alone, PASS with an
    empty argument, or whatever it holds: None, Empty and NonEmpty are those three.
#>
function Open-Pop3Session {
    param([string] $Mailbox, [ValidateSet('None', 'Empty', 'NonEmpty')] [string] $PassShape = 'Empty')
    $socket = Connect-SinkSocket -Port $Pop3Port
    try {
        $greeting = Read-Pop3Reply -Socket $socket
        if (-not $greeting.Ok) { throw "The POP3 greeting was not +OK: $($greeting.Text)" }
        [void](Invoke-Pop3Command -Socket $socket -Command "USER $Mailbox")
        $command = 'PASS '
        if ($PassShape -eq 'None') { $command = 'PASS' }
        if ($PassShape -eq 'NonEmpty') { $command = "PASS $NonEmptyPassValue" }
        $pass = Invoke-Pop3Command -Socket $socket -Command $command -AllowError
        if (-not $pass.Ok) { throw "USER $Mailbox then '$command' was refused: $($pass.Text)" }
    }
    catch {
        Close-SinkSocket -Socket $socket
        throw
    }
    return [pscustomobject]@{ Socket = $socket; Mailbox = $Mailbox }
}

function Close-Pop3Session {
    param($Session, [switch] $WithoutQuit)
    if ($null -eq $Session) { return }
    if (-not $WithoutQuit) {
        try { [void](Invoke-Pop3Command -Socket $Session.Socket -Command 'QUIT' -AllowError) } catch { }
    }
    Close-SinkSocket -Socket $Session.Socket
}

function Get-Pop3StatOf {
    param($Session)
    $reply = Invoke-Pop3Command -Socket $Session.Socket -Command 'STAT'
    $stat = ConvertFrom-Pop3Stat -Line $reply.Text
    if ($null -eq $stat) { throw "Could not read the STAT reply: $($reply.Text)" }
    return $stat
}

function Get-Pop3UidOf {
    param($Session, [int] $Number)
    $reply = Invoke-Pop3Command -Socket $Session.Socket -Command "UIDL $Number" -AllowError
    return (ConvertFrom-Pop3Uidl -Line $reply.Text)
}

# The only DELE in this file.
function Remove-Pop3Message {
    param($Session, [int] $Number, [string[]] $ProbeMailboxes)
    Assert-ProbeMailboxForDelete -Mailbox $Session.Mailbox -ProbeMailboxes $ProbeMailboxes
    return (Invoke-Pop3Command -Socket $Session.Socket -Command "DELE $Number" -AllowError)
}

# Empties a probe mailbox and gives how many mails it held. More than none means that an earlier run broke off in
# the middle.
function Clear-ProbeMailbox {
    param([string] $Mailbox, [string[]] $ProbeMailboxes)
    $session = Open-Pop3Session -Mailbox $Mailbox
    try {
        $stat = Get-Pop3StatOf -Session $session
        for ($n = 1; $n -le $stat.Count; $n++) {
            $del = Remove-Pop3Message -Session $session -Number $n -ProbeMailboxes $ProbeMailboxes
            if (-not $del.Ok) { throw "DELE $n in '$Mailbox' was refused: $($del.Text)" }
        }
        [void](Invoke-Pop3Command -Socket $session.Socket -Command 'QUIT')
        return $stat.Count
    }
    finally {
        Close-SinkSocket -Socket $session.Socket
    }
}

function Get-MailboxCount {
    param([string] $Mailbox)
    $session = Open-Pop3Session -Mailbox $Mailbox
    try { return (Get-Pop3StatOf -Session $session).Count }
    finally { Close-Pop3Session -Session $session }
}

# ---- The checks. A failure is noted and the run goes on, so that one run names every fault. ----

function New-ProbeMarker {
    return [Guid]::NewGuid().ToString('N').Substring(0, 12)
}

function Test-LoginShapes {
    param([string] $Mailbox)
    Write-SinkLog ''
    Write-SinkLog "POP3 logins with no stored password - mailbox '$Mailbox':"
    foreach ($shape in @('Empty', 'None', 'NonEmpty')) {
        $label = @{ Empty = "'PASS ' (an empty argument)"; None = "'PASS' (no argument at all)"; NonEmpty = "'PASS <any value>'" }[$shape]
        $session = $null
        try {
            $session = Open-Pop3Session -Mailbox $Mailbox -PassShape $shape
            [void](Get-Pop3StatOf -Session $session)
            Pass "POP3 accepts $label" 'and the session reaches TRANSACTION'
        }
        catch {
            Fail "POP3 accepts $label" ($_.Exception.Message + ' - Outlook may hold any password or none for this sink, and a sink that refuses one makes Outlook prompt, which on an unattended guest is a hang.')
        }
        finally {
            Close-Pop3Session -Session $session
        }
    }
}

function Invoke-RoundTripProof {
    param([string] $Address, [string] $Mailbox, [string[]] $ProbeMailboxes)
    Write-SinkLog ''
    Write-SinkLog "Round trip: SMTP ${SinkHost}:$SmtpPort -> mailbox '$Mailbox' -> POP3 ${SinkHost}:$Pop3Port."

    $message = New-ProbeMessage -Address $Address -Marker (New-ProbeMarker) -DateUtc ((Get-Date).ToUniversalTime())
    $clock = [System.Diagnostics.Stopwatch]::StartNew()
    try {
        $accepted = Submit-ProbeMessage -Address $Address -Message $message
        Pass 'the sink accepts a loopback submission' $accepted
    }
    catch {
        Fail 'the sink accepts a loopback submission' $_.Exception.Message
        return
    }

    $session = $null
    try {
        $session = Open-Pop3Session -Mailbox $Mailbox
        $stat = Get-Pop3StatOf -Session $session
        if ($stat.Count -ne 1) {
            Fail 'STAT reports exactly the submitted message' "STAT says $($stat.Count) message(s); the mailbox was emptied first, so it must be 1. Zero means the submission was accepted and dropped."
            return
        }
        Pass 'STAT reports exactly the submitted message' "1 message, $($stat.Octets) octets announced"

        $capa = Invoke-Pop3Command -Socket $session.Socket -Command 'CAPA' -AllowError
        if ($capa.Ok) {
            $caps = @(Read-Pop3MultiLine -Socket $session.Socket)
            Write-SinkLog "  ...  CAPA advertises: $($caps -join ', ')"
            if (@($caps | Where-Object { $_ -match '^STLS\b' }).Count -gt 0) {
                Fail 'CAPA offers no STLS' 'The tier profile sets POP3UseSSL=0; a sink that offers STLS is one Outlook may try to negotiate with.'
            }
            else { Pass 'CAPA offers no STLS' 'plain POP3, as the tier profile expects' }
        }
        else { Note "CAPA is not supported ($($capa.Text)); nothing advertised can be checked against behaviour." }

        $uid = Get-Pop3UidOf -Session $session -Number 1
        if ($null -eq $uid) { Fail 'UIDL answers for the message' 'UIDL 1 did not return an id. Outlook keys its already-seen state on UIDL.' }
        else {
            Pass 'UIDL answers for the message' $uid.Id
            $script:SeenIds += $uid.Id
        }

        $top = Invoke-Pop3Command -Socket $session.Socket -Command 'TOP 1 0' -AllowError
        if ($top.Ok) {
            $head = @(Read-Pop3MultiLine -Socket $session.Socket)
            $hasSubject = @($head | Where-Object { $_ -ceq ('Subject: ' + $message.Subject) }).Count -eq 1
            $hasBody = @($head | Where-Object { $_ -ceq ('marker ' + $message.Marker) }).Count -gt 0
            if ($hasSubject -and -not $hasBody) { Pass 'TOP 1 0 returns the headers and no body' "$($head.Count) line(s)" }
            else { Fail 'TOP 1 0 returns the headers and no body' "subject present=$hasSubject, body present=$hasBody" }
        }
        else { Fail 'TOP 1 0 returns the headers and no body' "TOP was refused: $($top.Text). CAPA advertises it, so a client that trusts CAPA would hit this." }

        [void](Invoke-Pop3Command -Socket $session.Socket -Command 'RETR 1')
        $body = @(Read-Pop3MultiLine -Socket $session.Socket)
        $problems = @(Get-ProbeBodyProblems -Message $message -Retrieved $body)
        if ($problems.Count -eq 0) {
            Pass 'RETR returns the message intact' "$($body.Count) line(s): subject, a bare '.', '.x', '..x' and the base64 part all unchanged"
        }
        else {
            Fail 'RETR returns the message intact' (($problems -join '; ') + '. This truncates or alters mail silently, which is the worst failure shape a test sink can have.')
        }

        $del = Remove-Pop3Message -Session $session -Number 1 -ProbeMailboxes $ProbeMailboxes
        if (-not $del.Ok) { Fail 'DELE is accepted' $del.Text }
        [void](Invoke-Pop3Command -Socket $session.Socket -Command 'QUIT')
    }
    catch {
        Fail 'the round trip completes' $_.Exception.Message
        return
    }
    finally {
        Close-SinkSocket -Socket $session.Socket
    }

    try {
        $after = Get-MailboxCount -Mailbox $Mailbox
        if ($after -eq 0) { Pass 'DELE is honoured at QUIT' 'the mailbox is empty on reconnect' }
        else { Fail 'DELE is honoured at QUIT' "STAT still says $after after DELE and QUIT. The tier profile leaves nothing on the server and relies on the sink draining; one that ignores DELE re-delivers the same mail for ever." }
    }
    catch { Fail 'DELE is honoured at QUIT' $_.Exception.Message }

    $elapsed = $clock.Elapsed.TotalSeconds
    if ($elapsed -le $RoundTripBudgetSeconds) { Pass 'the round trip fits its budget' (Format-Invariant '{0:N1} s of {1} s' @($elapsed, $RoundTripBudgetSeconds)) }
    else { Fail 'the round trip fits its budget' (Format-Invariant '{0:N1} s against {1} s. The live tests wait minutes for a mail, and that has to cover Outlook too.' @($elapsed, $RoundTripBudgetSeconds)) }
}

function Invoke-IsolationProof {
    param([string] $Address, [string] $Mailbox, [string] $OtherMailbox, [string[]] $ProbeMailboxes)
    Write-SinkLog ''
    Write-SinkLog "Isolation: mail for '$Mailbox' must be invisible to '$OtherMailbox'."
    try {
        [void](Submit-ProbeMessage -Address $Address -Message (New-ProbeMessage -Address $Address -Marker (New-ProbeMarker) -DateUtc ((Get-Date).ToUniversalTime())))
        $mine = Get-MailboxCount -Mailbox $Mailbox
        $theirs = Get-MailboxCount -Mailbox $OtherMailbox
        if ($mine -eq 1 -and $theirs -eq 0) {
            Pass 'a message is visible only to its own mailbox' "'$Mailbox' holds 1, '$OtherMailbox' holds 0"
        }
        else {
            Fail 'a message is visible only to its own mailbox' ("'$Mailbox' holds $mine (expected 1), '$OtherMailbox' holds $theirs (expected 0). " +
                'A sink that shows every login every message lets the dummy and identity accounts take each other''s mail, whichever polls first.')
        }
    }
    catch { Fail 'a message is visible only to its own mailbox' $_.Exception.Message }
    finally {
        try { [void](Clear-ProbeMailbox -Mailbox $Mailbox -ProbeMailboxes $ProbeMailboxes) } catch { Fail 'the probe mailbox drains after the isolation proof' $_.Exception.Message }
    }
}

<#
    RFC 1939 section 5: message numbers are fixed for the whole session. With a sink that numbers anew after a
    DELE, a client that sends "DELE 1" and "DELE 2" deletes the wrong message without noticing.
#>
function Invoke-OrdinalStabilityProof {
    param([string] $Address, [string] $Mailbox, [string[]] $ProbeMailboxes)
    Write-SinkLog ''
    Write-SinkLog 'Ordinal stability: two messages, DELE 1 - does the survivor keep its number?'
    $session = $null
    try {
        foreach ($i in 1..2) {
            [void](Submit-ProbeMessage -Address $Address -Message (New-ProbeMessage -Address $Address -Marker (New-ProbeMarker) -DateUtc ((Get-Date).ToUniversalTime())))
        }
        $session = Open-Pop3Session -Mailbox $Mailbox
        $stat = Get-Pop3StatOf -Session $session
        if ($stat.Count -ne 2) {
            Fail 'both messages are held' "STAT says $($stat.Count); expected 2."
            return
        }
        $u2 = Get-Pop3UidOf -Session $session -Number 2
        if ($null -eq $u2) { Fail 'ordinal stability can be measured' 'UIDL 2 returned no id.'; return }
        $script:SeenIds += $u2.Id
        $u1 = Get-Pop3UidOf -Session $session -Number 1
        if ($null -ne $u1) { $script:SeenIds += $u1.Id }

        $del = Remove-Pop3Message -Session $session -Number 1 -ProbeMailboxes $ProbeMailboxes
        if (-not $del.Ok) { Fail 'ordinal stability can be measured' "DELE 1 was refused: $($del.Text)"; return }

        $after2 = Get-Pop3UidOf -Session $session -Number 2
        $after1 = Get-Pop3UidOf -Session $session -Number 1
        if ($null -ne $after2 -and $after2.Id -ceq $u2.Id -and $null -eq $after1) {
            Pass 'message numbers stay fixed after a DELE' 'the survivor is still message 2 and message 1 answers -ERR, as RFC 1939 requires'
        }
        elseif ($null -ne $after1 -and $after1.Id -ceq $u2.Id) {
            Fail 'message numbers stay fixed after a DELE' 'After DELE 1 the survivor became message 1: this sink renumbers mid-session, so a client issuing DELE 1; DELE 2 deletes the wrong message.'
        }
        else {
            Fail 'message numbers stay fixed after a DELE' "After DELE 1: UIDL 1 -> $(if ($after1) { $after1.Id } else { '-ERR' }), UIDL 2 -> $(if ($after2) { $after2.Id } else { '-ERR' }); expected -ERR and $($u2.Id)."
        }

        $stat = Get-Pop3StatOf -Session $session
        if ($stat.Count -eq 1) { Pass 'STAT stops counting a message marked for deletion' '1 left' }
        else { Fail 'STAT stops counting a message marked for deletion' "STAT says $($stat.Count); expected 1." }

        $del = Remove-Pop3Message -Session $session -Number 2 -ProbeMailboxes $ProbeMailboxes
        if (-not $del.Ok) { Fail 'the survivor can be deleted by its original number' $del.Text }
        [void](Invoke-Pop3Command -Socket $session.Socket -Command 'QUIT')
    }
    catch { Fail 'ordinal stability can be measured' $_.Exception.Message }
    finally {
        if ($session) { Close-SinkSocket -Socket $session.Socket }
        try {
            $left = Get-MailboxCount -Mailbox $Mailbox
            if ($left -eq 0) { Pass 'the probe mailbox is empty afterwards' 'both deletes landed at QUIT' }
            else {
                Fail 'the probe mailbox is empty afterwards' "$left message(s) remain; draining them."
                [void](Clear-ProbeMailbox -Mailbox $Mailbox -ProbeMailboxes $ProbeMailboxes)
            }
        }
        catch { Fail 'the probe mailbox is empty afterwards' $_.Exception.Message }
    }
}

# A session that breaks off after DELE and before QUIT must delete nothing. Otherwise an interrupted fetch loses
# the mail.
function Invoke-AbortSemanticsProof {
    param([string] $Address, [string] $Mailbox, [string[]] $ProbeMailboxes)
    Write-SinkLog ''
    Write-SinkLog 'Abort semantics: DELE, then drop the connection without QUIT.'
    try {
        [void](Submit-ProbeMessage -Address $Address -Message (New-ProbeMessage -Address $Address -Marker (New-ProbeMarker) -DateUtc ((Get-Date).ToUniversalTime())))
        $session = Open-Pop3Session -Mailbox $Mailbox
        $uid = Get-Pop3UidOf -Session $session -Number 1
        if ($uid) { $script:SeenIds += $uid.Id }
        [void](Remove-Pop3Message -Session $session -Number 1 -ProbeMailboxes $ProbeMailboxes)
        Close-Pop3Session -Session $session -WithoutQuit
        Start-Sleep -Milliseconds 500
        $count = Get-MailboxCount -Mailbox $Mailbox
        if ($count -eq 1) { Pass 'a DELE without QUIT deletes nothing' 'the message is still there after the dropped session' }
        else { Fail 'a DELE without QUIT deletes nothing' "The mailbox holds $count; expected 1. A sink that deletes before QUIT loses mail whenever a fetch is interrupted." }
    }
    catch { Fail 'a DELE without QUIT deletes nothing' $_.Exception.Message }
    finally {
        try { [void](Clear-ProbeMailbox -Mailbox $Mailbox -ProbeMailboxes $ProbeMailboxes) } catch { Fail 'the probe mailbox drains after the abort proof' $_.Exception.Message }
    }
}

# Counts only: a mail that waits in an account's mailbox is Outlook's to collect, or the rest of an earlier run.
# Nothing here deletes it.
function Show-AccountMailboxes {
    Write-SinkLog ''
    Write-SinkLog 'Account mailboxes (read-only - opened, counted, closed; never emptied):'
    foreach ($address in @($AccountAddress)) {
        if (-not $address) { continue }
        try {
            $box = Get-InbucketMailboxName -Address $address
            $count = Get-MailboxCount -Mailbox $box
            $tail = 'nothing waiting'
            if ($count -gt 0) { $tail = "$count message(s) waiting for Outlook - if no run is in progress, that is an earlier run's undelivered mail" }
            Write-SinkLog ("  ...  {0,-24} mailbox '{1}': {2}" -f $address, $box, $tail)
        }
        catch { Note "could not read the mailbox for ${address}: $($_.Exception.Message)" }
    }
    Write-SinkLog '       An account''s POP3 user name must be exactly its mailbox name above - lowercase, no'
    Write-SinkLog '       domain, no +tag. The sink uses the USER verbatim as the mailbox to open.'
}

function Invoke-RestartProof {
    param($Layout, [string] $Address, [string] $Mailbox, [string[]] $ProbeMailboxes)
    Write-SinkLog ''
    Write-SinkLog "Restart through the scheduled task '$TaskName'."
    if (Test-OutlookRunning) {
        Note 'SKIPPED: Outlook is running, and a restart of the sink would disturb it. Close Outlook and run -Verify again to prove the restart.'
        return
    }

    if (-not (Stop-Sink)) {
        Fail 'the sink stops' "It was still running $ListenerWaitSeconds s after the task was ended and its process stopped."
        return
    }
    if (-not (Start-Sink -ExePath $Layout.Exe)) {
        Fail 'the sink starts through its scheduled task' "Its three listeners were not all up $ListenerWaitSeconds s after Start-ScheduledTask. Read $($Layout.SinkLog)."
        return
    }
    Pass 'the sink starts through its scheduled task' "listening on $SmtpPort, $Pop3Port and $WebPort again"

    try {
        $count = Get-MailboxCount -Mailbox $Mailbox
        if ($count -eq 0) { Pass 'nothing deleted comes back after a restart' 'the probe mailbox is still empty' }
        else { Fail 'nothing deleted comes back after a restart' "The probe mailbox holds $count after a restart. A sink that resurrects deleted mail re-delivers every past message into the hub Inbox." }

        [void](Submit-ProbeMessage -Address $Address -Message (New-ProbeMessage -Address $Address -Marker (New-ProbeMarker) -DateUtc ((Get-Date).ToUniversalTime())))
        $session = Open-Pop3Session -Mailbox $Mailbox
        try { $uid = Get-Pop3UidOf -Session $session -Number 1 }
        finally { Close-Pop3Session -Session $session }
        if ($null -eq $uid) { Fail 'message ids are not reused across a restart' 'UIDL 1 returned no id after the restart.' }
        elseif ($script:SeenIds -contains $uid.Id) {
            Fail 'message ids are not reused across a restart' "The first message after the restart got id '$($uid.Id)', already issued before it. Outlook keys its seen-state on UIDL; a reused id can make it skip new mail."
        }
        else { Pass 'message ids are not reused across a restart' "'$($uid.Id)' is new; $(@($script:SeenIds).Count) id(s) were issued before the restart" }
    }
    catch { Fail 'the sink works after a restart' $_.Exception.Message }
    finally {
        try { [void](Clear-ProbeMailbox -Mailbox $Mailbox -ProbeMailboxes $ProbeMailboxes) } catch { Fail 'the probe mailbox drains after the restart proof' $_.Exception.Message }
    }
}

# ---- The modes ----

function Show-Plan {
    $root = $InstallRoot.TrimEnd('\')
    $environment = @(Get-SinkEnvironment -Root $root -Smtp $SmtpPort -Pop3 $Pop3Port -Web $WebPort -Level $LogLevel)
    $pin = '<REQUIRED: -ExpectedSha256, recorded in Testbed/MEDIA.md>'
    if ($ExpectedSha256) { $pin = $ExpectedSha256 }

    Write-SinkLog 'PLAN. Dry run: nothing has been read, written or started.'
    Write-SinkLog ''
    Write-SinkLog "  package           : $PackagePath"
    Write-SinkLog "  pinned sha256     : $pin"
    Write-SinkLog "  install root      : $root   (payload one folder down, as the release zip lays it out)"
    Write-SinkLog "  launcher          : $(Join-Path $root $LauncherName)"
    Write-SinkLog "  scheduled task    : $TaskName   SYSTEM, at startup, no time limit, runs the launcher via cmd.exe"
    Write-SinkLog "  submission        : ${SinkHost}:$SmtpPort   SMTP, no TLS; AUTH optional and never checked"
    Write-SinkLog "  retrieval         : ${SinkHost}:$Pop3Port   POP3, no TLS; any password, including none"
    Write-SinkLog "  web UI            : ${SinkHost}:$WebPort   cannot be switched off, so loopback only"
    Write-SinkLog "  sink log          : $(Join-Path $root $SinkLogName)   (level $LogLevel)"
    Write-SinkLog "  this script's log : $LogPath"
    Write-SinkLog ''
    Write-SinkLog '  Mailboxes. A message for NAME@anything is filed under mailbox "name"; POP3 USER name reads it.'
    foreach ($a in @($AccountAddress)) {
        $box = '<unusable address>'
        try { $box = Get-InbucketMailboxName -Address $a } catch { }
        Write-SinkLog ("    account  {0,-32} -> '{1}'   read-only here, never emptied" -f $a, $box)
    }
    $isolation = Get-IsolationAddress -Address $ProbeAddress
    foreach ($a in @($ProbeAddress, $isolation)) {
        $box = '<unusable address>'
        try { $box = Get-InbucketMailboxName -Address $a } catch { }
        Write-SinkLog ("    probe    {0,-32} -> '{1}'   the only mailboxes -Verify deletes from" -f $a, $box)
    }
    $problem = Get-ProbeMailboxProblem -Probe $ProbeAddress -Accounts $AccountAddress
    if ($problem) { Write-SinkLog "    REFUSED: $problem" }
    Write-SinkLog ''
    Write-SinkLog '  Environment the launcher sets, and why:'
    foreach ($e in $environment) {
        Write-SinkLog ("    {0}={1}" -f $e.Name, $e.Value)
        Write-SinkLog ("        {0}" -f $e.Why)
    }
    Write-SinkLog ''
    Write-SinkLog '  Three places must agree on the ports, or the tier fails in a way nothing diagnoses:'
    Write-SinkLog "    - the live-test settings mailSink block   (submitPort $SmtpPort, retrievePort $Pop3Port)"
    Write-SinkLog "    - the tier profile's POP3Port / SMTPPort  (Testbed/guest/New-TierProfile.ps1)"
    Write-SinkLog '    - this script'
}

function Invoke-Execute {
    Assert-TestbedGuestIdentity -Why $GuestGuardWhy
    Assert-Elevated $ElevatedWhy
    Assert-OutlookNotRunning $OutlookRunningWhy
    Open-Log
    Write-SinkLog '== Execute =='

    $rootProblem = Get-InstallRootProblem -Path $InstallRoot
    if ($rootProblem) { throw "REFUSING: -InstallRoot '$InstallRoot' is unusable - $rootProblem." }
    $probeProblem = Get-ProbeMailboxProblem -Probe $ProbeAddress -Accounts $AccountAddress
    if ($probeProblem) { throw "REFUSING: $probeProblem" }

    # The package and its hash.
    if (-not (Test-Path -LiteralPath $PackagePath -PathType Leaf)) {
        throw "REFUSING: no package at $PackagePath. It is STAGED MEDIA: Testbed/host/Get-TestbedMedia.ps1 fetches it on the host and Testbed/host/Copy-ToGuest.ps1 brings it here. It is never downloaded on the guest."
    }
    $actual = (Get-FileHash -LiteralPath $PackagePath -Algorithm SHA256).Hash
    $hashProblem = Get-Sha256Problem -Expected $ExpectedSha256 -Actual $actual
    if ($hashProblem) { throw "REFUSING: $hashProblem`nA mismatch means 'check the hash', not necessarily 'the file is bad' - confirm which release you staged against Testbed/MEDIA.md." }
    Pass 'the package matches its pin' $actual

    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [System.IO.Compression.ZipFile]::OpenRead($PackagePath)
    try { $entries = @($zip.Entries | ForEach-Object { $_.FullName }) }
    finally { $zip.Dispose() }
    $appFolder = Get-ZipAppFolder -EntryNames $entries
    if (-not $appFolder) { throw "REFUSING: $ExeName is at the root of the package, not in a versioned folder. That is not the release zip this script and Testbed/MEDIA.md describe." }
    Pass 'the package holds one inbucket.exe, one folder deep' "$appFolder ($($entries.Count) entries)"
    $version = Get-VersionFromFolderName -FolderName $appFolder
    if ($version) { Write-SinkLog "  version from the package layout: $version" }

    $root = $InstallRoot.TrimEnd('\')
    $appDir = Join-Path $root $appFolder
    $exe = Join-Path $appDir $ExeName

    # The ports, before anything is stopped or written. A sink that runs already from under the install root may
    # hold them, whichever version it is.
    $running = @(Get-SinkProcess -AnyUnderRoot | ForEach-Object { [int] $_.ProcessId })
    $reserved = Get-ExcludedPortRange
    if (-not $reserved.Readable) { Note 'the reserved-port list could not be read; a bind failure would look like a packaging fault.' }
    $portsOk = $true
    foreach ($pair in @(@('submission', $SmtpPort), @('retrieval', $Pop3Port), @('web UI', $WebPort))) {
        if ($reserved.Readable -and (Test-PortInRange -Port $pair[1] -Ranges $reserved.Ranges)) {
            Fail "$($pair[0]) port $($pair[1]) is usable" 'It is inside a Windows reserved TCP range: nothing listens there and the bind fails anyway. Choose another port and carry it into the tier profile and the settings mailSink block too.'
            $portsOk = $false
            continue
        }
        $ep = Get-ListeningEndpoint -Port $pair[1]
        if ($null -ne $ep -and -not ($running -contains $ep.OwningProcess)) {
            Fail "$($pair[0]) port $($pair[1]) is free" "pid $($ep.OwningProcess) ($($ep.ProcessName)) already listens on $($ep.AllAddresses -join ', ')."
            $portsOk = $false
        }
    }
    if (-not $portsOk) { throw 'REFUSING to install: the ports above cannot be used. Nothing has been written.' }
    Pass 'all three ports are usable' "$SmtpPort, $Pop3Port and $WebPort - free, and outside every reserved range"

    # Stop an earlier sink.
    if ($null -ne (Get-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue) -or $running.Count -gt 0) {
        Write-SinkLog "  an earlier install is present; stopping it to reconfigure in place"
        if (-not (Stop-Sink)) { throw "The existing sink did not stop within $ListenerWaitSeconds s." }
    }

    # Unpack.
    if (-not (Test-Path -LiteralPath $root)) { New-Item -ItemType Directory -Path $root -Force | Out-Null; Write-SinkLog "  created $root" }
    if ($Force -or -not (Test-Path -LiteralPath $exe)) {
        Expand-Archive -LiteralPath $PackagePath -DestinationPath $root -Force
        Get-ChildItem -LiteralPath $appDir -Recurse -File | Unblock-File
        Write-SinkLog "  unpacked into $appDir"
    }
    else { Write-SinkLog "  $exe is already present; leaving the payload alone (-Force replaces it)" }
    if (-not (Test-Path -LiteralPath $exe -PathType Leaf)) { throw "REFUSING: $exe is not there after unpacking." }
    Pass 'the payload is in place' ("$exe, sha256 " + (Get-FileHash -LiteralPath $exe -Algorithm SHA256).Hash)

    $lua = Join-Path $appDir $LuaScriptName
    if (Test-Path -LiteralPath $lua) { throw "REFUSING: $lua exists. Inbucket runs a Lua script of that name from its working directory on every message, and nothing in this testbed puts one there." }

    $store = Join-Path $root $StoreDirName
    if (-not (Test-Path -LiteralPath $store)) { New-Item -ItemType Directory -Path $store -Force | Out-Null; Write-SinkLog "  created $store" }

    # The launcher.
    $layout = Get-SinkLayout
    if ($layout.ExeCount -ne 1) { throw "REFUSING: $($layout.ExeCount) copies of $ExeName sit one folder below $root. Remove the stale one (or -Uninstall -Execute first) so there is no doubt which one runs." }
    $environment = @(Get-SinkEnvironment -Root $root -Smtp $SmtpPort -Pop3 $Pop3Port -Web $WebPort -Level $LogLevel)
    $launcherText = ConvertTo-LauncherText -ExePath $layout.Exe -AppDir $layout.AppDir -SinkLogPath $layout.SinkLog -Environment $environment
    [System.IO.File]::WriteAllText($layout.Launcher, $launcherText, (New-Object System.Text.ASCIIEncoding))
    if ([System.IO.File]::ReadAllText($layout.Launcher) -cne $launcherText) { throw 'The launcher read back differently from what was written. Refusing to continue.' }
    Pass 'the launcher reads back byte-identical' $layout.Launcher

    # The scheduled task.
    $action = New-ScheduledTaskAction -Execute $CmdExe -Argument ('/d /c "{0}"' -f $layout.Launcher) -WorkingDirectory $layout.AppDir
    $trigger = New-ScheduledTaskTrigger -AtStartup
    $principal = New-ScheduledTaskPrincipal -UserId 'SYSTEM' -LogonType ServiceAccount -RunLevel Highest
    $settings = New-ScheduledTaskSettingsSet -ExecutionTimeLimit ([TimeSpan]::Zero) -RestartCount 3 -RestartInterval (New-TimeSpan -Minutes 1) `
        -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -StartWhenAvailable -MultipleInstances IgnoreNew -Priority 4
    [void](Register-ScheduledTask -TaskName $TaskName -Action $action -Trigger $trigger -Principal $principal -Settings $settings -Force `
        -Description 'Loopback SMTP + POP3 mail sink (Inbucket) for the OutlookAI live test tier. Written by Testbed/guest/Install-MailSink.ps1.')
    $taskProblems = @(Get-TaskDefinitionProblems -Snapshot (Get-TaskSnapshot) -LauncherPath $layout.Launcher)
    if ($taskProblems.Count -gt 0) { throw ("The task read back wrong: " + ($taskProblems -join '; ')) }
    Pass 'the scheduled task reads back as registered' "$TaskName - SYSTEM, at startup, no time limit"

    if (-not (Start-Sink -ExePath $layout.Exe)) {
        throw "The sink did not bring up all three listeners within $ListenerWaitSeconds s of Start-ScheduledTask. Read $($layout.SinkLog) - Inbucket logs its startup there, including a failed bind."
    }
    Pass 'the sink is running' "started through the task; listening on $SmtpPort, $Pop3Port and $WebPort"

    return (Invoke-Verify -SkipGuards)
}

function Invoke-Verify {
    param([switch] $SkipGuards)
    if (-not $SkipGuards) {
        Assert-TestbedGuestIdentity -Why $GuestGuardWhy
        Assert-Elevated $ElevatedWhy
        Open-Log
    }
    Write-SinkLog ''
    Write-SinkLog '== Verify =='

    $probeProblem = Get-ProbeMailboxProblem -Probe $ProbeAddress -Accounts $AccountAddress
    if ($probeProblem) { throw "REFUSING: $probeProblem" }
    $probeBox = Get-InbucketMailboxName -Address $ProbeAddress
    $isolationAddress = Get-IsolationAddress -Address $ProbeAddress
    $isolationBox = Get-InbucketMailboxName -Address $isolationAddress
    $probeBoxes = @($probeBox, $isolationBox)

    # What is installed.
    $layout = Get-SinkLayout
    $snapshot = Get-TaskSnapshot
    if ($layout.ExeCount -eq 0 -and -not $snapshot.Exists) {
        Write-SinkLog "  no $ExeName under $($layout.Root) and no task '$TaskName'."
        return $VerdictAbsent
    }
    if ($layout.ExeCount -ne 1) {
        Fail "exactly one $ExeName is installed" "$($layout.ExeCount) found one folder below $($layout.Root)."
        return $VerdictBroken
    }
    Pass "exactly one $ExeName is installed" $layout.Exe

    try {
        $versionRun = Invoke-NativeLines -FilePath $layout.Exe -Arguments @('-version')
        $versionOut = [string] ((@($versionRun.Lines) + @($versionRun.ErrorLines)) -join ' ')
        $expectedVersion = Get-VersionFromFolderName -FolderName (Split-Path -Leaf $layout.AppDir)
        if ($expectedVersion -and $versionOut -notmatch [regex]::Escape($expectedVersion)) {
            $m = [regex]::Match($versionOut, '\d+\.\d+\.\d+')
            if ($m.Success) { Fail 'the exe reports the version its folder names' "folder says $expectedVersion, the exe says '$versionOut'" }
            else { Note "the exe reports version '$versionOut'; its folder names $expectedVersion" }
        }
        else { Pass 'the exe reports the version its folder names' $versionOut.Trim() }
    }
    catch { Note "'$ExeName -version' could not be run: $($_.Exception.Message)" }

    $taskProblems = @(Get-TaskDefinitionProblems -Snapshot $snapshot -LauncherPath $layout.Launcher)
    if ($taskProblems.Count -eq 0) { Pass 'the scheduled task starts the sink with the guest' "$TaskName - SYSTEM, at startup, no time limit, state $($snapshot.State)" }
    else { foreach ($p in $taskProblems) { Fail 'the scheduled task starts the sink with the guest' $p } }

    $environment = @(Get-SinkEnvironment -Root $layout.Root -Smtp $SmtpPort -Pop3 $Pop3Port -Web $WebPort -Level $LogLevel)
    $wanted = ConvertTo-LauncherText -ExePath $layout.Exe -AppDir $layout.AppDir -SinkLogPath $layout.SinkLog -Environment $environment
    if (-not (Test-Path -LiteralPath $layout.Launcher)) { Fail 'the launcher is what this script writes' "$($layout.Launcher) does not exist." }
    elseif ([System.IO.File]::ReadAllText($layout.Launcher) -cne $wanted) {
        Fail 'the launcher is what this script writes' "$($layout.Launcher) differs from what these parameters render (-LogLevel $LogLevel, ports $SmtpPort/$Pop3Port/$WebPort). Re-run -Execute with the parameters you mean; do not edit the file."
    }
    else { Pass 'the launcher is what this script writes' $layout.Launcher }

    if (Test-Path -LiteralPath (Join-Path $layout.AppDir $LuaScriptName)) {
        Fail 'no Lua script sits in the working directory' "$LuaScriptName would run on every message. Nothing in this testbed puts one there."
    }
    else { Pass 'no Lua script sits in the working directory' 'the Lua extension is inert' }

    # The running process and its ports.
    $procs = @(Get-SinkProcess -ExePath $layout.Exe)
    if ($procs.Count -ne 1) {
        Fail 'the sink process is running' "$($procs.Count) $ExeName process(es) from $($layout.Exe). Start-ScheduledTask '$TaskName', or read $($layout.SinkLog)."
        return $VerdictBroken
    }
    $proc = $procs[0]
    $boot = (Get-CimInstance -ClassName Win32_OperatingSystem -Property LastBootUpTime).LastBootUpTime
    $start = Get-SinkStartFacts ($proc.CreationDate - $boot).TotalSeconds
    Pass 'the sink process is running' (Format-Invariant 'pid {0}, started {1:yyyy-MM-dd HH:mm:ss}, {2}' @($proc.ProcessId, $proc.CreationDate, $start.After))
    if ($start.Note) { Note $start.Note }

    foreach ($pair in @(@('submission', $SmtpPort), @('retrieval', $Pop3Port), @('web UI', $WebPort))) {
        $ep = Get-ListeningEndpoint -Port $pair[1]
        if ($null -eq $ep) { Fail "the $($pair[0]) listener is up" "nothing listens on port $($pair[1])."; continue }
        if (-not ($ep.Pids -contains [int] $proc.ProcessId) -or $ep.Pids.Count -ne 1) {
            Fail "the $($pair[0]) listener is the sink's" "port $($pair[1]) is held by pid(s) $($ep.Pids -join ', '), not by the sink (pid $($proc.ProcessId))."
            continue
        }
        $wide = @($ep.AllAddresses | Where-Object { $_ -cne $SinkHost })
        if ($wide.Count -gt 0) { Fail "the $($pair[0]) listener is loopback-only" "it is also bound to $($wide -join ', '): an open relay on a test VM. Do NOT answer that with a firewall rule." }
        else { Pass "the $($pair[0]) listener is loopback-only" "${SinkHost}:$($pair[1]), pid $($proc.ProcessId)" }
    }

    try {
        $rules = @(Get-NetFirewallApplicationFilter -ErrorAction Stop |
                Where-Object { $_.Program -and [string]::Equals([string] $_.Program, $layout.Exe, [System.StringComparison]::OrdinalIgnoreCase) })
        if ($rules.Count -eq 0) { Pass 'no firewall rule names the sink' 'none needed: loopback traffic is not filtered' }
        else { Fail 'no firewall rule names the sink' "$($rules.Count) rule(s) name $($layout.Exe). A loopback listener needs none; a rule is evidence somebody worked around a wide bind." }
    }
    catch { Note "the firewall rules could not be read ($($_.Exception.Message)); a rule for the sink would not be reported." }

    # The checks over SMTP and POP3.
    Write-SinkLog ''
    Write-SinkLog "Probe mailboxes: '$probeBox' and '$isolationBox' - the only mailboxes this script empties."
    foreach ($box in $probeBoxes) {
        try {
            $residue = Clear-ProbeMailbox -Mailbox $box -ProbeMailboxes $probeBoxes
            if ($residue -gt 0) { Note "'$box' held $residue message(s) from an earlier run that died mid-proof; removed." }
        }
        catch { Fail "the probe mailbox '$box' can be emptied" $_.Exception.Message }
    }

    Test-LoginShapes -Mailbox $probeBox
    Invoke-RoundTripProof -Address $ProbeAddress -Mailbox $probeBox -ProbeMailboxes $probeBoxes
    Invoke-IsolationProof -Address $ProbeAddress -Mailbox $probeBox -OtherMailbox $isolationBox -ProbeMailboxes $probeBoxes
    Invoke-OrdinalStabilityProof -Address $ProbeAddress -Mailbox $probeBox -ProbeMailboxes $probeBoxes
    Invoke-AbortSemanticsProof -Address $ProbeAddress -Mailbox $probeBox -ProbeMailboxes $probeBoxes
    Show-AccountMailboxes
    Invoke-RestartProof -Layout $layout -Address $ProbeAddress -Mailbox $probeBox -ProbeMailboxes $probeBoxes

    if ($script:Failures.Count -gt 0) { return $VerdictBroken }
    return $VerdictReady
}

function Invoke-Uninstall {
    Assert-TestbedGuestIdentity -Why $GuestGuardWhy
    Assert-Elevated $ElevatedWhy
    Assert-OutlookNotRunning $OutlookRunningWhy
    Open-Log
    Write-SinkLog '== Uninstall =='

    $rootProblem = Get-InstallRootProblem -Path $InstallRoot
    if ($rootProblem) { throw "REFUSING: -InstallRoot '$InstallRoot' is unusable - $rootProblem." }
    $layout = Get-SinkLayout

    if (Test-Path -LiteralPath $layout.Root) {
        $looksLikeOurs = (Test-Path -LiteralPath $layout.Launcher) -or ($layout.ExeCount -gt 0)
        if (-not $looksLikeOurs) { throw "REFUSING to delete $($layout.Root): it holds neither $LauncherName nor an $ExeName, so it does not look like a sink this script installed." }
    }

    [void](Stop-Sink)
    if ($null -ne (Get-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue)) {
        Unregister-ScheduledTask -TaskName $TaskName -Confirm:$false
        Write-SinkLog "  unregistered task $TaskName"
    }
    else { Write-SinkLog "  task $TaskName already absent" }

    if (Test-Path -LiteralPath $layout.Root) {
        Remove-Item -LiteralPath $layout.Root -Recurse -Force
        Write-SinkLog "  removed $($layout.Root)"
    }
    else { Write-SinkLog "  $($layout.Root) already absent" }

    if ($null -ne (Get-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue)) { Fail 'the task is gone' "'$TaskName' still exists." }
    else { Pass 'the task is gone' $TaskName }
    if (Test-Path -LiteralPath $layout.Root) { Fail 'the install root is gone' "$($layout.Root) still exists." }
    else { Pass 'the install root is gone' $layout.Root }
    foreach ($port in @($SmtpPort, $Pop3Port, $WebPort)) {
        $ep = Get-ListeningEndpoint -Port $port
        if ($null -ne $ep -and $ep.ProcessName -eq 'inbucket') { Fail "nothing of the sink listens on $port" "pid $($ep.OwningProcess) still does." }
    }
}

# ---- -SelfTest: no socket, no process, no file, no registry ----

function Invoke-SelfTest {
    # Loaded here and nowhere else: this script goes to a guest without ScriptHelpers.ps1, and never runs with
    # -SelfTest there.
    . (Join-Path $PSScriptRoot 'ScriptHelpers.ps1')
    Start-SelfTest

    # The name of a mailbox, as Inbucket makes it.
    Assert-SelfTestEqual 'a plain address names its local part'            'tier'                  (Get-InbucketMailboxName 'tier@vm.invalid')
    Assert-SelfTestEqual 'mailbox names are lowercased'                    'tier'                  (Get-InbucketMailboxName 'Tier@VM.Invalid')
    Assert-SelfTestEqual 'a +tag is cut off'                               'tier'                  (Get-InbucketMailboxName 'tier+extra@vm.invalid')
    Assert-SelfTestEqual 'the identity account gets its own mailbox'       'identity'              (Get-InbucketMailboxName 'identity@vm.invalid')
    Assert-SelfTestEqual 'the probe mailbox'                               'outlookai-sink-probe'  (Get-InbucketMailboxName 'outlookai-sink-probe@vm.invalid')
    Assert-SelfTestThrows 'an address with no @ is refused'               { Get-InbucketMailboxName 'no-at-sign' } "no '@'"
    Assert-SelfTestThrows 'a space in the local part is refused'          { Get-InbucketMailboxName 'bad space@vm.invalid' } 'character'
    Assert-SelfTestThrows 'an empty local part is refused'                { Get-InbucketMailboxName '@vm.invalid' } 'empty local part'
    Assert-SelfTestThrows 'a local part that is only a +tag is refused'   { Get-InbucketMailboxName '+x@vm.invalid' } 'empty mailbox'

    # The probe never shares a mailbox with an account.
    Assert-SelfTestEqual 'the isolation twin'                              'outlookai-sink-probe-isolation@vm.invalid' (Get-IsolationAddress 'outlookai-sink-probe@vm.invalid')
    Assert-SelfTestEqual 'the defaults are disjoint'                       $null                (Get-ProbeMailboxProblem -Probe 'outlookai-sink-probe@vm.invalid' -Accounts @('tier@vm.invalid', 'identity@vm.invalid'))
    $clash = Get-ProbeMailboxProblem -Probe 'tier@elsewhere.invalid' -Accounts @('tier@vm.invalid')
    Assert-SelfTestEqual 'a probe in an account mailbox is refused'        $true                   ([bool] $clash -and $clash.Contains("mailbox 'tier'"))
    Assert-SelfTestEqual 'a probe that folds into an account after the naming rules is refused' $true ([bool] (Get-ProbeMailboxProblem -Probe 'TIER+probe@vm.invalid' -Accounts @('tier@vm.invalid')))
    Assert-SelfTestEqual 'an isolation twin that is an account is refused' $true                   ([bool] (Get-ProbeMailboxProblem -Probe 'x@vm.invalid' -Accounts @('x-isolation@vm.invalid')))
    Assert-SelfTestThrows 'DELE in an account mailbox is refused'         { Assert-ProbeMailboxForDelete -Mailbox 'tier' -ProbeMailboxes @('outlookai-sink-probe', 'outlookai-sink-probe-isolation') } 'REFUSING to DELE'
    Assert-SelfTestThrows 'DELE matches mailbox names ordinally'          { Assert-ProbeMailboxForDelete -Mailbox 'Outlookai-Sink-Probe' -ProbeMailboxes @('outlookai-sink-probe') } 'REFUSING to DELE'
    $allowed = $true
    try { Assert-ProbeMailboxForDelete -Mailbox 'outlookai-sink-probe' -ProbeMailboxes @('outlookai-sink-probe', 'outlookai-sink-probe-isolation') } catch { $allowed = $false }
    Assert-SelfTestEqual 'DELE in a probe mailbox is allowed'              $true                   $allowed

    # The storage path, and what cmd.exe would interpret.
    Assert-SelfTestEqual 'the drive colon becomes $'                       'C$\OutlookAI-Sink\store' (ConvertTo-InbucketStoragePath 'C:\OutlookAI-Sink\store')
    Assert-SelfTestThrows 'a comma is refused'                            { ConvertTo-InbucketStoragePath 'C:\a,b' } "','"
    Assert-SelfTestThrows 'a relative path is refused'                    { ConvertTo-InbucketStoragePath 'relative\store' } 'absolute'
    Assert-SelfTestThrows 'a $ in the path is refused'                    { ConvertTo-InbucketStoragePath 'C:\x$y' } "','"
    Assert-SelfTestEqual 'an ordinary path is cmd-safe'                    $null                (Get-CmdUnsafeReason 'C:\OutlookAI-Sink\run-sink.cmd')
    Assert-SelfTestEqual 'a % is not'                                      $true                   ([bool] (Get-CmdUnsafeReason 'a%b'))
    Assert-SelfTestEqual 'an & is not'                                     $true                   ([bool] (Get-CmdUnsafeReason 'a&b'))
    Assert-SelfTestEqual 'a double quote is not'                           $true                   ([bool] (Get-CmdUnsafeReason 'a"b'))
    Assert-SelfTestEqual 'a line break is not'                             $true                   ([bool] (Get-CmdUnsafeReason "a`r`nb"))

    # Install roots: -Uninstall deletes one with everything in it.
    Assert-SelfTestEqual 'the default install root is fine'                $null                (Get-InstallRootProblem 'C:\OutlookAI-Sink')
    Assert-SelfTestEqual 'a drive root is refused'                         $true                   ([bool] (Get-InstallRootProblem 'C:\'))
    Assert-SelfTestEqual 'the Windows directory is refused'                $true                   ([bool] (Get-InstallRootProblem 'C:\Windows'))
    Assert-SelfTestEqual 'a directory inside Program Files is refused'     $true                   ([bool] (Get-InstallRootProblem 'C:\Program Files\Sink'))
    Assert-SelfTestEqual 'the Users directory is refused'                  $true                   ([bool] (Get-InstallRootProblem 'C:\Users'))
    Assert-SelfTestEqual 'a relative path is refused'                      $true                   ([bool] (Get-InstallRootProblem 'OutlookAI-Sink'))
    Assert-SelfTestEqual 'a UNC path is refused'                           $true                   ([bool] (Get-InstallRootProblem '\\server\share\sink'))
    Assert-SelfTestEqual 'whitespace is refused'                           $true                   ([bool] (Get-InstallRootProblem 'C:\Outlook Sink'))

    # The settings and the launcher.
    $envList = @(Get-SinkEnvironment -Root 'C:\OutlookAI-Sink' -Smtp 25 -Pop3 110 -Web 9000 -Level 'info')
    $byName = @{}
    foreach ($e in $envList) { $byName[$e.Name] = $e.Value }
    Assert-SelfTestEqual 'the environment, in order' 'INBUCKET_LOGLEVEL,INBUCKET_MAILBOXNAMING,INBUCKET_SMTP_ADDR,INBUCKET_POP3_ADDR,INBUCKET_WEB_ADDR,INBUCKET_SMTP_TLSENABLED,INBUCKET_POP3_TLSENABLED,INBUCKET_STORAGE_TYPE,INBUCKET_STORAGE_PARAMS,INBUCKET_STORAGE_RETENTIONPERIOD,INBUCKET_STORAGE_MAILBOXMSGCAP' (($envList | ForEach-Object { $_.Name }) -join ',')
    Assert-SelfTestEqual 'every setting says why'                          $envList.Count          (@($envList | Where-Object { $_.Why -and $_.Why.Length -gt 20 }).Count)
    Assert-SelfTestEqual 'SMTP binds loopback'                             '127.0.0.1:25'          $byName['INBUCKET_SMTP_ADDR']
    Assert-SelfTestEqual 'POP3 binds loopback'                             '127.0.0.1:110'         $byName['INBUCKET_POP3_ADDR']
    Assert-SelfTestEqual 'the web UI binds loopback'                       '127.0.0.1:9000'        $byName['INBUCKET_WEB_ADDR']
    Assert-SelfTestEqual 'mailboxes are named by local part'               'local'                 $byName['INBUCKET_MAILBOXNAMING']
    Assert-SelfTestEqual 'the store is on disk'                            'file'                  $byName['INBUCKET_STORAGE_TYPE']
    Assert-SelfTestEqual 'the store path is written in the $ syntax'       'path:C$\OutlookAI-Sink\store' $byName['INBUCKET_STORAGE_PARAMS']
    Assert-SelfTestEqual 'TLS is off on both protocols'                    'false|false'           ($byName['INBUCKET_SMTP_TLSENABLED'] + '|' + $byName['INBUCKET_POP3_TLSENABLED'])

    $exe = 'C:\OutlookAI-Sink\inbucket_3.1.1_windows_amd64\inbucket.exe'
    $appDir = 'C:\OutlookAI-Sink\inbucket_3.1.1_windows_amd64'
    $launcher = ConvertTo-LauncherText -ExePath $exe -AppDir $appDir -SinkLogPath 'C:\OutlookAI-Sink\inbucket.log' -Environment $envList
    $lfCount = ([regex]::Matches($launcher, "`n")).Count
    $crlfCount = ([regex]::Matches($launcher, "`r`n")).Count
    Assert-SelfTestEqual 'the launcher ends every line with CRLF'          $lfCount                $crlfCount
    Assert-SelfTestEqual 'the launcher is ASCII'                           $true                   ($launcher -cmatch '^[\x00-\x7F]*$')
    Assert-SelfTestEqual 'the launcher sets each variable exactly once'    $envList.Count          (@($envList | Where-Object { ([regex]::Matches($launcher, [regex]::Escape(('set "{0}={1}"' -f $_.Name, $_.Value)))).Count -eq 1 }).Count)
    $launcherLines = @($launcher.TrimEnd("`r", "`n") -split "`r`n")
    Assert-SelfTestEqual 'the launcher runs the exe last, logging to a file' ('"' + $exe + '" -logfile "C:\OutlookAI-Sink\inbucket.log"') $launcherLines[-1]
    Assert-SelfTestEqual 'and changes into its folder first'               ('cd /d "' + $appDir + '"') $launcherLines[-2]
    $other = ConvertTo-LauncherText -ExePath $exe -AppDir $appDir -SinkLogPath 'C:\OutlookAI-Sink\inbucket.log' -Environment (Get-SinkEnvironment -Root 'C:\OutlookAI-Sink' -Smtp 25 -Pop3 110 -Web 9000 -Level 'debug')
    Assert-SelfTestEqual 'a different log level renders a different launcher, so drift is visible' $true ($other -cne $launcher)
    Assert-SelfTestThrows 'an exe path cmd would interpret is refused'    { ConvertTo-LauncherText -ExePath 'C:\a%b\inbucket.exe' -AppDir 'C:\a' -SinkLogPath 'C:\a\l.log' -Environment $envList } 'Refusing to write a launcher'
    Assert-SelfTestThrows 'a setting cmd would interpret is refused'      { ConvertTo-LauncherText -ExePath $exe -AppDir $appDir -SinkLogPath 'C:\l.log' -Environment @([pscustomobject]@{ Name = 'X'; Value = 'a&b' }) } 'X is unusable'

    # The package's layout.
    $entries = @('inbucket_3.1.1_windows_amd64/LICENSE', 'inbucket_3.1.1_windows_amd64/ui/dist/index.html', 'inbucket_3.1.1_windows_amd64/inbucket.exe')
    Assert-SelfTestEqual 'the release zip holds the exe one folder deep'   'inbucket_3.1.1_windows_amd64' (Get-ZipAppFolder $entries)
    Assert-SelfTestEqual 'an exe at the root is reported as such'          ''                      (Get-ZipAppFolder @('inbucket.exe', 'LICENSE'))
    Assert-SelfTestEqual 'backslash separators are understood'             'inbucket_3.1.1_windows_amd64' (Get-ZipAppFolder @('inbucket_3.1.1_windows_amd64\inbucket.exe'))
    Assert-SelfTestEqual 'the exe name is matched case-insensitively'      'x'                     (Get-ZipAppFolder @('x/Inbucket.EXE'))
    Assert-SelfTestThrows 'a package with no exe is refused'              { Get-ZipAppFolder @('README.md') } 'holds no'
    Assert-SelfTestThrows 'a package with two exes is refused'            { Get-ZipAppFolder @('a/inbucket.exe', 'b/inbucket.exe') } 'Refusing to guess'
    Assert-SelfTestThrows 'an exe buried deeper is refused'               { Get-ZipAppFolder @('a/b/inbucket.exe') } 'folders deep'
    Assert-SelfTestEqual 'the version is read off the folder name'         '3.1.1'                 (Get-VersionFromFolderName 'inbucket_3.1.1_windows_amd64')
    Assert-SelfTestEqual 'and nothing is invented for another name'        $null                (Get-VersionFromFolderName 'something-else')

    # The hash.
    $good = '232fb49c92f88505be1feceb4be90b70ca59bb7853216dee7c8b2814c85235d0'
    Assert-SelfTestEqual 'a matching hash in either case passes'           $null                (Get-Sha256Problem -Expected $good -Actual $good.ToUpperInvariant())
    Assert-SelfTestEqual 'surrounding whitespace is ignored'               $null                (Get-Sha256Problem -Expected (" $good ") -Actual $good)
    Assert-SelfTestEqual 'a missing hash is refused, not defaulted'        $true                   ((Get-Sha256Problem -Expected '' -Actual $good).Contains('mandatory'))
    Assert-SelfTestEqual 'something that is not a SHA-256 is refused'      $true                   ((Get-Sha256Problem -Expected 'abc' -Actual $good).Contains('not a SHA-256'))
    $mismatch = Get-Sha256Problem -Expected $good -Actual ('0' * 64)
    Assert-SelfTestEqual 'a mismatch names both values'                    $true                   ($mismatch.Contains($good.ToUpperInvariant()) -and $mismatch.Contains('0' * 64))

    # Reserved port ranges.
    $netsh = @('', 'Protocol tcp Port Exclusion Ranges', '', 'Start Port    End Port', '----------    --------', '      5357        5357', '     50000       50059     *', '     49709       49808', '', '* - Administered port exclusions.')
    $ranges = @(Get-ExcludedPortRangeFromText -Lines $netsh)
    Assert-SelfTestEqual 'three reserved ranges are read, the administered one included' 3 $ranges.Count
    Assert-SelfTestEqual 'with their bounds'                               '5357-5357|50000-50059|49709-49808' (($ranges | ForEach-Object { '{0}-{1}' -f $_.Start, $_.End }) -join '|')
    Assert-SelfTestEqual 'a port inside one is caught'                     $true                   (Test-PortInRange -Port 50010 -Ranges $ranges)
    Assert-SelfTestEqual 'the SMTP port is not'                            $false                  (Test-PortInRange -Port 25 -Ranges $ranges)
    Assert-SelfTestEqual 'an empty table has no ranges'                    0                       @(Get-ExcludedPortRangeFromText -Lines @()).Count

    # SMTP replies and dot-stuffing.
    Assert-SelfTestEqual 'a one-line reply'                                220                     (ConvertFrom-SmtpReplyLines @('220 inbucket Inbucket SMTP ready')).Code
    $multi = ConvertFrom-SmtpReplyLines @('250-inbucket Hello', '250-8BITMIME', '250 SIZE 10240000')
    Assert-SelfTestEqual 'a multi-line reply takes its code from the last line' '250|3'           ('{0}|{1}' -f $multi.Code, $multi.LineCount)
    Assert-SelfTestEqual 'garbage has no code'                             0                       (ConvertFrom-SmtpReplyLines @('xyz')).Code
    $plain = @('.', '.a', '..b', 'c', '')
    $stuffed = @(ConvertTo-DotStuffedLines $plain)
    Assert-SelfTestEqual 'every leading period gains one on the way out'   @('..', '..a', '...b', 'c', '') $stuffed
    Assert-SelfTestEqual 'a single line comes back as one line'            @('..x')               @(ConvertTo-DotStuffedLines @('.x'))
    $decoded = ConvertFrom-DotStuffedLines (@($stuffed) + @('.'))
    Assert-SelfTestEqual 'and loses exactly one on the way back'           $plain                  $decoded.Lines
    Assert-SelfTestEqual 'the terminator is recognised'                    $true                   $decoded.Terminated
    Assert-SelfTestEqual 'a response that just stops is not terminated'    $false                  (ConvertFrom-DotStuffedLines @('a', 'b')).Terminated

    # POP3 status lines.
    $stat = ConvertFrom-Pop3Stat '+OK 2 320'
    Assert-SelfTestEqual 'STAT is read'                                    '2|320'                 ('{0}|{1}' -f $stat.Count, $stat.Octets)
    Assert-SelfTestEqual 'an empty mailbox is read'                        0                       (ConvertFrom-Pop3Stat '+OK 0 0').Count
    Assert-SelfTestEqual 'an -ERR is not a STAT'                           $null                (ConvertFrom-Pop3Stat '-ERR STAT command must have no arguments')
    $uid = ConvertFrom-Pop3Uidl '+OK 1 20260924T150405-0000'
    Assert-SelfTestEqual 'a UIDL line is read'                             '1|20260924T150405-0000' ('{0}|{1}' -f $uid.Number, $uid.Id)
    Assert-SelfTestEqual 'a deleted message has no UIDL'                   $null                (ConvertFrom-Pop3Uidl '-ERR You deleted message 1')

    # The probe mail, made with the guests' Dutch formats.
    $saved = [System.Threading.Thread]::CurrentThread.CurrentCulture
    try {
        [System.Threading.Thread]::CurrentThread.CurrentCulture = New-Object System.Globalization.CultureInfo('nl-NL')
        $probe = New-ProbeMessage -Address 'outlookai-sink-probe@vm.invalid' -Marker 'abc123def456' -DateUtc (New-Object DateTime(2026, 9, 24, 13, 5, 9, [DateTimeKind]::Utc))
    }
    finally { [System.Threading.Thread]::CurrentThread.CurrentCulture = $saved }
    Assert-SelfTestEqual 'the Date header is RFC 5322 whatever the culture' 'Date: Thu, 24 Sep 2026 13:05:09 +0000' $probe.DateHeader
    $saved = [System.Threading.Thread]::CurrentThread.CurrentCulture
    try {
        [System.Threading.Thread]::CurrentThread.CurrentCulture = New-Object System.Globalization.CultureInfo('nl-NL')
        $printed = Format-Invariant '{0:N1} s, {1:N0} s after boot' @(1.5, 1234)
    }
    finally { [System.Threading.Thread]::CurrentThread.CurrentCulture = $saved }
    Assert-SelfTestEqual 'printed numbers ignore the guests'' nl-NL formats' '1.5 s, 1,234 s after boot' $printed
    Assert-SelfTestEqual 'the subject starts with the live-tier tag'       $true                   $probe.Subject.StartsWith('[OutlookAI-McpTest] ', [System.StringComparison]::Ordinal)
    Assert-SelfTestEqual 'and never carries the corpus tag'                $false                  $probe.Subject.Contains('OutlookAI-Corpus')
    Assert-SelfTestEqual 'the body has one bare period'                    1                       @($probe.Lines | Where-Object { $_ -ceq '.' }).Count
    Assert-SelfTestEqual 'an intact retrieval has no problems'             0                       @(Get-ProbeBodyProblems -Message $probe -Retrieved $probe.Lines).Count
    $cut = @($probe.Lines[0..10])
    Assert-SelfTestEqual 'a body cut at the bare period is caught'         $true                   (@(Get-ProbeBodyProblems -Message $probe -Retrieved $cut).Count -ge 2)
    $unstuffedWrong = @($probe.Lines | ForEach-Object { if ($_ -ceq '.leading period must survive') { '..leading period must survive' } else { $_ } })
    Assert-SelfTestEqual 'a path that did not unstuff is caught'           $true                   (((Get-ProbeBodyProblems -Message $probe -Retrieved $unstuffedWrong) -join ' ').Contains('dot-stuffing'))
    $noAttachment = @($probe.Lines | Where-Object { $_ -cne $probe.AttachmentB64 })
    Assert-SelfTestEqual 'a lost attachment is caught'                     $true                   (((Get-ProbeBodyProblems -Message $probe -Retrieved $noAttachment) -join ' ').Contains('attachment'))
    $noSubject = @($probe.Lines | Where-Object { -not $_.StartsWith('Subject:') })
    Assert-SelfTestEqual 'a lost subject is caught'                        $true                   (((Get-ProbeBodyProblems -Message $probe -Retrieved $noSubject) -join ' ').Contains('subject'))

    # When it started, against the boot.
    $start = Get-SinkStartFacts 41.2
    Assert-SelfTestEqual 'a sink that came up with the guest gets no note'  '41 s after boot|'      "$($start.After)|$($start.Note)"
    Assert-SelfTestTrue  'one that was started later gets one'             ((Get-SinkStartFacts 4000).Note.Contains('proves it starts WITH the guest'))
    $start = Get-SinkStartFacts -199807
    Assert-SelfTestTrue  'and after a resume from the saved state it says that this cannot be told' ($start.Note.Contains('cannot be told') -and -not $start.After.Contains('199'))

    # The scheduled task.
    $launcherPath = 'C:\OutlookAI-Sink\run-sink.cmd'
    $goodTask = [pscustomobject]@{
        Exists = $true; State = 'Running'; Enabled = $true; TriggerKinds = @('MSFT_TaskBootTrigger'); UserId = 'SYSTEM'
        ActionCount = 1; Execute = 'C:\WINDOWS\System32\cmd.exe'; Arguments = '/d /c "C:\OutlookAI-Sink\run-sink.cmd"'
        ExecutionTimeLimit = 'PT0S'; MultipleInstances = 'IgnoreNew'
    }
    function Copy-Task($t, [hashtable] $changes) {
        $c = $t.PSObject.Copy()
        foreach ($k in $changes.Keys) { $c.$k = $changes[$k] }
        return $c
    }
    Assert-SelfTestEqual 'a correct task has no problems'                  0                       @(Get-TaskDefinitionProblems -Snapshot $goodTask -LauncherPath $launcherPath).Count
    Assert-SelfTestEqual 'the SID spelling of SYSTEM is accepted'          0                       @(Get-TaskDefinitionProblems -Snapshot (Copy-Task $goodTask @{ UserId = 'S-1-5-18' }) -LauncherPath $launcherPath).Count
    Assert-SelfTestEqual 'a missing task is reported'                      'the scheduled task does not exist' ((Get-TaskDefinitionProblems -Snapshot ([pscustomobject]@{ Exists = $false }) -LauncherPath $launcherPath) -join '')
    Assert-SelfTestEqual 'the three-day default time limit is caught'      $true                   (((Get-TaskDefinitionProblems -Snapshot (Copy-Task $goodTask @{ ExecutionTimeLimit = 'PT72H' }) -LauncherPath $launcherPath) -join ' ').Contains('three days'))
    Assert-SelfTestEqual 'a task for a user is caught'                     $true                   (((Get-TaskDefinitionProblems -Snapshot (Copy-Task $goodTask @{ UserId = 'vmadmin' }) -LauncherPath $launcherPath) -join ' ').Contains('not SYSTEM'))
    Assert-SelfTestEqual 'a logon trigger is caught'                       $true                   (((Get-TaskDefinitionProblems -Snapshot (Copy-Task $goodTask @{ TriggerKinds = @('MSFT_TaskLogonTrigger') }) -LauncherPath $launcherPath) -join ' ').Contains('at startup'))
    Assert-SelfTestEqual 'a second trigger is caught'                      $true                   (@(Get-TaskDefinitionProblems -Snapshot (Copy-Task $goodTask @{ TriggerKinds = @('MSFT_TaskBootTrigger', 'MSFT_TaskLogonTrigger') }) -LauncherPath $launcherPath).Count -ge 1)
    Assert-SelfTestEqual 'a task running another launcher is caught'       $true                   (((Get-TaskDefinitionProblems -Snapshot (Copy-Task $goodTask @{ Arguments = '/d /c "C:\elsewhere\run.cmd"' }) -LauncherPath $launcherPath) -join ' ').Contains('do not name the launcher'))
    Assert-SelfTestEqual 'a disabled task is caught'                       $true                   (((Get-TaskDefinitionProblems -Snapshot (Copy-Task $goodTask @{ Enabled = $false }) -LauncherPath $launcherPath) -join ' ').Contains('disabled'))
    Assert-SelfTestEqual 'two actions are caught'                          $true                   (((Get-TaskDefinitionProblems -Snapshot (Copy-Task $goodTask @{ ActionCount = 2 }) -LauncherPath $launcherPath) -join ' ').Contains('exactly one action'))
    Assert-SelfTestEqual 'parallel instances are caught'                   $true                   (((Get-TaskDefinitionProblems -Snapshot (Copy-Task $goodTask @{ MultipleInstances = 'Parallel' }) -LauncherPath $launcherPath) -join ' ').Contains('IgnoreNew'))

    Write-Host ''
    Write-Host 'What -SelfTest cannot prove, and only a guest run can:'
    Write-Host '  - that Inbucket 3.1.1 behaves as its source reads: an empty PASS accepted, DELE at QUIT,'
    Write-Host '    numbers fixed after DELE, TOP working, mailboxes isolated, ids never reused (-Verify);'
    Write-Host '  - that the scheduled task starts it at boot as SYSTEM with no window (reboot, then -Verify);'
    Write-Host '  - whether Outlook logs in to it with the password that New-TierProfile.ps1 -StoreSinkPassword stored.'
    return (Complete-SelfTest)
}

# ---- The run ----

if ($SelfTest) {
    # [-1], because anything else that reaches the output would turn the count into a list.
    $failed = [int] (@(Invoke-SelfTest)[-1])
    if ($failed -gt 0) { exit 1 }
    exit 0
}

if ($Verify -and $Execute) { throw 'Pass -Execute or -Verify, not both: -Execute runs the whole verification when it finishes.' }
if ($Uninstall -and $Verify) { throw 'Pass -Uninstall or -Verify, not both.' }

$verdict = $null
if ($Uninstall) {
    if (-not $Execute) {
        Write-SinkLog 'PLAN: stop the sink, unregister its task, delete the install root. Dry run: nothing done.'
        Write-SinkLog "  task         : $TaskName"
        Write-SinkLog "  install root : $InstallRoot"
        Write-SinkLog 'Re-run with -Uninstall -Execute.'
        exit 0
    }
    Invoke-Uninstall
}
elseif ($Verify) {
    $verdict = Invoke-Verify
}
elseif ($Execute) {
    $verdict = Invoke-Execute
}
else {
    Show-Plan
    Write-SinkLog ''
    Write-SinkLog 'Dry run. Re-run with -ExpectedSha256 <hash from Testbed/MEDIA.md> -Execute.'
    exit 0
}

Write-SinkLog ''
if ($script:Failures.Count -gt 0) {
    Write-SinkLog ("{0} check(s) FAILED:" -f $script:Failures.Count)
    foreach ($f in $script:Failures) { Write-SinkLog "  - $f" }
}
if ($verdict) {
    Write-SinkLog "VERDICT: $verdict"
    switch ($verdict) {
        $VerdictReady  { Write-SinkLog '  The sink answers SMTP and POP3 on loopback and hands back exactly what it was given. Outlook logs in to it only with a stored password: New-TierProfile.ps1 -StoreSinkPassword stores one.' }
        $VerdictAbsent { Write-SinkLog '  Nothing is installed. Run with -ExpectedSha256 <hash> -Execute.' }
        $VerdictBroken { Write-SinkLog "  Something that should work does not. The FAIL lines say which; the sink's own log is $(Join-Path $InstallRoot.TrimEnd('\') $SinkLogName)." }
    }
}
if ($script:LogReady) { Write-Host ''; Write-Host "Log: $LogPath" }

if ($script:Failures.Count -gt 0) { exit 1 }
if ($verdict -eq $VerdictAbsent) { exit 3 }
exit 0
