# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    The self-test of Install-MailSink.ps1, which loads it for its -SelfTest and runs it. Not run on its own.

.DESCRIPTION
    It calls the script's own functions with made-up input: no socket, no process, no file and no registry. It stays behind
    when the script goes to a guest, where nobody runs its self-test.
#>

# Every check. Returns the exit code, 0 when all held.
function Test-MailSinkScript {
    # Loaded here, because the script itself travels to a guest without ScriptHelpers.ps1 and holds copies of what it needs.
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
