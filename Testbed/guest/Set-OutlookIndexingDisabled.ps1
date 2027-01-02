# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

#Requires -Version 5.1

<#
.SYNOPSIS
    Takes a test guest's Outlook out of the Windows Search index, or with -Enable puts it in, and then asks Windows Search
    itself which of the two is true.

.DESCRIPTION
    Runs on a test guest, in Windows PowerShell 5.1. Never run it on a PC with real mail: there it would empty Outlook's own
    search. It refuses there.

    The testbed needs both kinds of guest: OutlookAI-Indexed, whose mail is in the index, and OutlookAI-Unindexed, whose
    mail is not. Both are built from the same answer file, and this script makes the difference.

    "Not indexed" means that Windows Search answers and has no row for the mailbox. It does not mean that Windows Search
    cannot be reached, which gives OutlookAI other answers: outlook_health then says index.provider = "unavailable: ..."
    and leaves index.perStore out. So this script never stops or disables the Windows Search service for good, and nothing
    else on these guests may: the crawl scope is set and read inside that service, and a live test checks that it starts
    automatically.

    What it needs:
      * The user whose Outlook is meant: the rule is per Windows user (mapi16://{SID}/). A session over PowerShell Direct
        as vmadmin is that user.
      * A 64-bit PowerShell, because the index's OLE DB provider needs one.
      * For -Execute: an elevated session, and Outlook closed (Testbed/host/Restart-Guest.ps1).
      * SearchCrawlScope.cs and ScriptHelpers.ps1 beside it.

    What -Execute does to take Outlook out, in this order:
      1. Adds a user rule that excludes mapi16://{SID}/ from the crawl scope, through Windows' documented Crawl Scope
         Manager API. The API is the only way in: an administrator may only read those registry keys. It asks the service
         afterwards, and throws when that does not say "excluded".
      2. Waits until the indexer has removed the Outlook rows it already has, for at most -PurgeMinutes. The indexer begins
         that by itself a minute or two after the rule, and 20,000 rows were gone in under 5 minutes. It has to come before
         the next steps: a restart of the service ends the removal for good, and the rows then stay, also after a reboot.
      3. Sets the policy "Prevent indexing Microsoft Office Outlook" (PreventIndexingOutlook = 1 under
         HKLM\SOFTWARE\Policies\Microsoft\Windows\Windows Search). The policy is no crawl-scope rule: by itself it removes
         no row and leaves the service saying "included". But Outlook reads it, turns its own instant search off, and does
         not add itself to a crawl scope it is not in yet. So it comes beside the rule.
      4. Restarts the service, so that it starts with the policy in place.
    With -RebuildCatalog the whole catalog is thrown away afterwards, and step 2 is skipped.

    What -Enable -Execute does: the policy to 0, a restart of the service, and a rule that includes mapi16://{SID}/, with a
    search root for it when the service has none.

    The rule alone indexes nothing. The crawl needs Outlook running and not elevated (Start-OutlookUnelevated.ps1): an
    elevated Outlook does not use Windows Search. 20,000 mails take about 8 to 10 minutes from Outlook's start.

    Then it verifies, as -Verify alone does. It asks the service what it says of the scope, looks in the catalog for any row
    at all, for an Outlook row and for a mail, and counts the Outlook rows of each store. It does that twice, -SettleMinutes
    apart, because one reading cannot tell "not indexed" from "not indexed yet". The verdicts:

      INDEXED        In scope, the same number of Outlook rows twice and at least -MinimumOutlookRows, nothing left in the
                     catalog's queues, and the catalog idle.
      UNINDEXED      Twice no Outlook row and no mail, a rule or the policy keeps Outlook out, and no rule brings it in.
      SETTLING       No answer yet: the readings differ, the crawl goes on, there are too few rows, or there are rows under
                     an exclusion. Wait and run -Verify again. Also when the policy is set while a rule still brings Outlook
                     in: that does not pass by waiting, run -Execute.
      NOT-IN-SCOPE   No Outlook row, and nothing keeps Outlook out, but no rule brings it in either. Waiting does not change
                     that. On the indexed guest, run -Enable -Execute.
      NO-INDEXER     Windows Search does not run, or did not answer one of the questions. That is a failure, though it looks
                     like "no rows".

    Exit codes: with -Execute, 0 when the verdict is the one it was asked for or SETTLING, because the service has confirmed
    the change by then; with -Verify, 0 for INDEXED or UNINDEXED only. Else 1, also when the rows were not gone within
    -PurgeMinutes: it then leaves the policy and the service alone, so that the removal can go on, and can be run again.

    It can be run again at any time, and undone with the other direction. It never starts Outlook, never uses Outlook or
    MAPI, and touches no profile and no mail.

.PARAMETER ExpectedUser
    The users a test guest may be logged on as. Anybody else is refused.

.PARAMETER ExpectedComputerNamePrefix
    What a test guest's computer name starts with. Any other computer is refused.

.PARAMETER Execute
    Writes. Without it, and without -Verify, the script only says what it would do.

.PARAMETER Enable
    With -Execute: puts Outlook in the index instead of out of it. The verdict is usually SETTLING, because the crawl takes
    longer than the script waits; run -Verify again until it says INDEXED.

.PARAMETER Verify
    Only says what the state is. Writes nothing and needs no elevation.

.PARAMETER RebuildCatalog
    With -Execute: throws the whole catalog away at the end, and Windows indexes again what is in scope
    (ISearchCatalogManager::Reset). Use it when rows are left after an exclusion.

.PARAMETER PurgeMinutes
    How long to wait for the indexer to remove the rows it has, before the policy and the restart.

.PARAMETER SettleMinutes
    The minutes between two readings. 0 reads twice at once, which cannot tell "not indexed" from "not indexed yet".

.PARAMETER WaitMinutes
    How long to go on reading, every -SettleMinutes, while the verdict is SETTLING. So one call waits for a crawl and says
    when it was done. 0 takes two readings.

.PARAMETER MinimumOutlookRows
    How many Outlook rows INDEXED needs. Pass the number of mails the guest has, so that one indexed mail is not enough.

.PARAMETER InteropPath
    Where SearchCrawlScope.cs is. Without it, beside this script.

.PARAMETER LogPath
    The log. Everything the script prints goes there too.

.PARAMETER SelfTest
    Checks the verdicts on made-up readings, this file's own text, and SearchCrawlScope.cs compiled by this PowerShell. Reads
    no registry and asks no service.

.EXAMPLE
    .\Set-OutlookIndexingDisabled.ps1 -Execute
    .\Set-OutlookIndexingDisabled.ps1 -Enable -Execute
    .\Set-OutlookIndexingDisabled.ps1 -Verify -SettleMinutes 1 -WaitMinutes 30 -MinimumOutlookRows 20000
#>
[CmdletBinding()]
param(
    [string[]] $ExpectedUser = @('vmadmin'),
    [string]   $ExpectedComputerNamePrefix = 'OAI-',
    [switch]   $Execute,
    [switch]   $Enable,
    [switch]   $Verify,
    [switch]   $RebuildCatalog,
    [int]      $SettleMinutes = 10,
    [int]      $MinimumOutlookRows = 1,
    [int]      $WaitMinutes = 0,
    [int]      $PurgeMinutes = 15,
    [string]   $InteropPath,
    [string]   $LogPath = 'C:\OutlookAI-Q5\set-outlook-indexing.log',
    [switch]   $SelfTest
)

$ErrorActionPreference = 'Stop'

# Not as the parameter's default: Windows PowerShell 5.1 with -File leaves $PSScriptRoot empty while it works those out.
if (-not $InteropPath) { $InteropPath = Join-Path $PSScriptRoot 'SearchCrawlScope.cs' }

# The registry this script reads and writes. It writes the policy only.
$SearchPolicyKey = 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\Windows Search'
$SearchPolicyName = 'PreventIndexingOutlook'   # documented in Search.admx

$CsmRoot = 'HKLM:\SOFTWARE\Microsoft\Windows Search\CrawlScopeManager\Windows\SystemIndex'
$WorkingSetRules = Join-Path $CsmRoot 'WorkingSetRules'
$SearchRoots = Join-Path $CsmRoot 'SearchRoots'

$WSearchServiceKey = 'HKLM:\SYSTEM\CurrentControlSet\Services\WSearch'

# The follow flags of the rule. Outlook's own rule has 0 too, by the registry; the API cannot read them back
# (ISearchScopeRule::get_FollowFlags is documented as not supported).
$MapiRuleFollowFlags = 0

# The connection string of the mail server (OutlookAI.Core/IndexSearch/IndexClients.cs, OleDbIndexClient.ConnectionString).
$CollatorConnectionString = "Provider=Search.CollatorDSO;Extended Properties='Application=Windows';"

# How long counting the Outlook rows may take, in seconds. It reads every row, and ADO's default of 30 s ends it with
# QUERY_E_TIMEDOUT (0x80041607) on a large index: 74,444 rows took 26 s, and 180,989 rows more than 30. A count that fails
# gives the verdict NO-INDEXER for a healthy index. The probes for one row keep the default.
$CountCommandTimeoutSeconds = 900

# As the mail server asks it (OutlookAI.Core/IndexSearch/WsSqlBuilder.cs).
$ProbeControlSql = 'SELECT TOP 1 System.ItemUrl FROM SystemIndex'
$ProbeMailSql = "SELECT TOP 1 System.ItemUrl FROM SystemIndex WHERE System.Kind='email'"

$ClusionReasonNames = @{ 0 = 'UNKNOWNSCOPE'; 1 = 'DEFAULT'; 2 = 'USER'; 3 = 'GROUPPOLICY' }   # SearchAPI.h:2697-2702
$CatalogStatusNames = @{ 0 = 'IDLE'; 1 = 'PAUSED'; 2 = 'RECOVERING'; 3 = 'FULL_CRAWL'; 4 = 'INCREMENTAL_CRAWL'; 5 = 'PROCESSING_NOTIFICATIONS'; 6 = 'SHUTTING_DOWN' }   # SearchAPI.h:3720-3729

# Say, the guards and the self-test's assertions. Say also writes to $LogPath.
. (Join-Path $PSScriptRoot 'ScriptHelpers.ps1')

# What the guards say when they refuse. They also hold for -Verify, which reads a list of mails out of the index.
$GuestGuardWhy = @"
This script changes whether Outlook is in the Windows Search index. On a machine with real mail
on it that silently empties mail search - for every account, in Outlook's own search box as well
as through this project's tools - or indexes mail somebody excluded on purpose, and nothing
announces either. It is not a mistake anyone notices on the day they make it.

The testbed guests autologon as 'vmadmin' (Testbed/README.md section 2), and
Testbed/host/New-AnswerFile.ps1 derives their computer name by replacing 'OutlookAI-' with
'OAI-', so a guest built from the answer file matches both axes. If you named a guest something
else, say so:

    -ExpectedUser <username> -ExpectedComputerNamePrefix <prefix>

Do not 'fix' this by widening either default. The defaults are the guard.
"@

$BitnessWhy = @"
The Search.CollatorDSO provider needs a 64-bit PowerShell. In this one every catalog probe below would
fail, and this script would report NO-INDEXER on a machine whose index is perfectly healthy.
"@

$ElevatedWhy = @"
-Execute writes an HKLM policy value and restarts a service. An unelevated run would fail
somewhere in the middle, having written some things and not others, which is the one outcome
worse than not running at all.
"@

# Microsoft says: "The PST provider is very sensitive to the indexing state changing while the PST is open. If the state
# changes, the PST may end up kicking off an installer to repair Outlook."
# https://learn.microsoft.com/en-us/archive/blogs/stephen_griffin/wrapped-pst-and-indexing
$OutlookRunningWhy = @"
Microsoft documents that the PST provider is "very sensitive to the indexing state changing
while the PST is open", and that if the state changes "the PST may end up kicking off an
installer to repair Outlook". This script changes precisely that state and then restarts
WSearch. Testbed/host/Restart-Guest.ps1 quits Outlook the way mailbox-safety rule 7 describes
and restarts the guest without forcing anything.

This refusal does not apply to -Verify, which only reads.
"@

function Get-CurrentUserSid {
    return ([System.Security.Principal.WindowsIdentity]::GetCurrent()).User.Value
}

# The scope of this user's Outlook, in the form Outlook itself writes it: the SID in braces, and a slash at the end.
function Get-MapiScopeUrl {
    return 'mapi16://{' + (Get-CurrentUserSid) + '}/'
}

# ---- The crawl scope, through its documented API (SearchCrawlScope.cs).
function Import-CrawlScopeInterop {
    if ('OutlookAI.Testbed.SearchScope.CrawlScope' -as [type]) { return }
    if (-not (Test-Path -LiteralPath $InteropPath)) {
        throw @"
The crawl-scope interop is not here: $InteropPath

Stage Testbed/guest/SearchCrawlScope.cs BESIDE this script - every mode of this script reads or
writes the crawl scope through it. Copy both files:

    Testbed/host/Copy-ToGuest.ps1 -VMName <guest> -Path Testbed/guest/Set-OutlookIndexingDisabled.ps1,Testbed/guest/SearchCrawlScope.cs -Destination C:\OutlookAI-Q5\
"@
    }
    # Windows PowerShell 5.1's compiler does not take '#nullable', not even inside an inactive #if, and the test project
    # needs that line. So it is taken out here.
    $source = [IO.File]::ReadAllText($InteropPath) -replace '(?m)^#nullable.*$', ''
    Add-Type -TypeDefinition $source
}

# Asks the search service up to three times: in the first seconds after it started it can fail a question, with 0xC004365A
# for one. Throws what it said to the last try.
function Invoke-ServiceQuestion([scriptblock] $Question, [int] $PauseSeconds = 5) {
    for ($attempt = 1; ; $attempt++) {
        # ps51-native-stderr-ok: a script block with calls to the search service's API, no program
        try { return (& $Question) }
        catch { if ($attempt -ge 3) { throw } }
        Start-Sleep -Seconds $PauseSeconds
    }
}

# What the service says of this user's Outlook scope, with the policy and all rules applied, and every rule and root for
# mapi it has. Does not throw: a service that cannot be reached is a reading too (Reached = $false).
function Get-ScopeView {
    $url = Get-MapiScopeUrl
    try {
        Import-CrawlScopeInterop
        return Invoke-ServiceQuestion {
            $inc = [OutlookAI.Testbed.SearchScope.CrawlScope]::IncludedInCrawlScope($url)
            $rules = @([OutlookAI.Testbed.SearchScope.CrawlScope]::ReadRules() | Where-Object { $_.Url -like 'mapi*' })
            $roots = @([OutlookAI.Testbed.SearchScope.CrawlScope]::ReadRoots() | Where-Object { $_.Url -like 'mapi*' })
            $reasonName = 'reason ' + $inc[1]
            if ($ClusionReasonNames.ContainsKey([int]$inc[1])) { $reasonName = $ClusionReasonNames[[int]$inc[1]] }
            [pscustomobject]@{ Reached = $true; Url = $url; Included = ($inc[0] -ne 0); Reason = [int]$inc[1]; ReasonName = $reasonName; Rules = $rules; Roots = $roots; Error = $null }
        }
    }
    catch {
        return [pscustomobject]@{ Reached = $false; Url = $url; Included = $false; Reason = -1; ReasonName = 'unreadable'; Rules = @(); Roots = @(); Error = $_.Exception.Message }
    }
}

function Get-CatalogCounters {
    try {
        Import-CrawlScopeInterop
        $c = Invoke-ServiceQuestion { [OutlookAI.Testbed.SearchScope.CrawlScope]::ReadCounters() }
        $statusName = 'status ' + $c.Status
        if ($CatalogStatusNames.ContainsKey([int]$c.Status)) { $statusName = $CatalogStatusNames[[int]$c.Status] }
        return [pscustomobject]@{
            Reached = $true; Status = $c.Status; StatusName = $statusName; PausedReason = $c.PausedReason
            NumberOfItems = $c.NumberOfItems; Queued = ($c.IncrementalCount + $c.NotificationQueue + $c.HighPriorityQueue)
            Incremental = $c.IncrementalCount; Notifications = $c.NotificationQueue; HighPriority = $c.HighPriorityQueue
            IndexerVersion = $c.IndexerVersion; Error = $null
        }
    }
    catch {
        return [pscustomobject]@{ Reached = $false; Status = -1; StatusName = 'unreadable'; PausedReason = -1; NumberOfItems = -1; Queued = -1; Incremental = -1; Notifications = -1; HighPriority = -1; IndexerVersion = ''; Error = $_.Exception.Message }
    }
}

# Writes the user rule for this user's Outlook, and when including also the search root it needs, if there is none.
function Set-MapiScopeRule {
    param([Parameter(Mandatory = $true)] [bool] $Include)
    Import-CrawlScopeInterop
    $url = Get-MapiScopeUrl
    $verb = 'EXCLUDE'
    if ($Include) { $verb = 'INCLUDE' }
    $before = Get-ScopeView
    Say ("  crawl scope (service) before: {0} included={1} reason={2}" -f $url, $before.Included, $before.ReasonName)
    [OutlookAI.Testbed.SearchScope.CrawlScope]::SetUserRule($url, $Include, $Include, [uint32]$MapiRuleFollowFlags)
    $rootNote = ''
    if ($Include) { $rootNote = ' + AddRoot (if missing)' }
    Say ("  AddUserScopeRule({0}, {1}, overrideChildren=TRUE, followFlags={2}){3} + SaveAll: done" -f $url, $verb, $MapiRuleFollowFlags, $rootNote)
}

function Assert-ScopeIs {
    param([Parameter(Mandatory = $true)] [bool] $Included)
    $view = Get-ScopeView
    Say ("  crawl scope (service) now:    {0} included={1} reason={2}" -f $view.Url, $view.Included, $view.ReasonName)
    if (-not $view.Reached) { throw "The crawl scope could not be read back from the service: $($view.Error)" }
    if ($view.Included -ne $Included) {
        throw ("The service does not report the state that was written: IncludedInCrawlScopeEx says included={0} reason={1}, wanted included={2}. " -f $view.Included, $view.ReasonName, $Included) +
            'The documented precedence is Group Policy > user rules > default rules: if the reason is GROUPPOLICY, the policy value is what decides.'
    }
}

# ---- The crawl scope in the registry, to print beside what the service says. It is only read.
function Get-MapiRegistryRules {
    $wanted = Get-MapiScopeUrl
    $found = @()
    foreach ($container in @($WorkingSetRules, $SearchRoots)) {
        if (-not (Test-Path -LiteralPath $container)) { continue }
        foreach ($child in Get-ChildItem -LiteralPath $container -ErrorAction SilentlyContinue) {
            $values = Get-ItemProperty -LiteralPath $child.PSPath -ErrorAction SilentlyContinue
            if (-not $values) { continue }
            $url = $values.URL
            if (-not $url) { continue }
            if ($url -notlike 'mapi*') { continue }
            $found += [pscustomobject]@{
                Container  = Split-Path -Leaf $container
                KeyName    = $child.PSChildName
                Url        = $url
                IsThisUser = ($url -eq $wanted)
                Include    = $values.Include
                Suppress   = $values.Suppress
                Default    = $values.Default
                Policy     = $values.Policy
            }
        }
    }

    return @($found)
}

function Get-PolicyValue {
    if (-not (Test-Path -LiteralPath $SearchPolicyKey)) { return $null }
    $p = Get-ItemProperty -LiteralPath $SearchPolicyKey -ErrorAction SilentlyContinue
    if (-not $p) { return $null }
    return $p.$SearchPolicyName
}

function Get-WSearchState {
    $start = $null
    if (Test-Path -LiteralPath $WSearchServiceKey) {
        $k = Get-ItemProperty -LiteralPath $WSearchServiceKey -ErrorAction SilentlyContinue
        if ($k) { $start = $k.Start }
    }

    $startMode = 'unknown'
    if ($start -eq 2) { $startMode = 'automatic' }
    elseif ($start -eq 3) { $startMode = 'manual' }
    elseif ($start -eq 4) { $startMode = 'disabled' }
    elseif ($null -ne $start) { $startMode = "other($start)" }

    $status = 'absent'
    $svc = Get-Service -Name 'WSearch' -ErrorAction SilentlyContinue
    if ($svc) { $status = [string]$svc.Status }

    $indexerRunning = $false
    if (@(Get-Process -Name 'SearchIndexer' -ErrorAction SilentlyContinue).Count -gt 0) { $indexerRunning = $true }

    return [pscustomobject]@{
        StartValue     = $start
        StartMode      = $startMode
        Status         = $status
        IndexerRunning = $indexerRunning
    }
}

# ---- The catalog, read through ADODB with Search.CollatorDSO, the second way in of the mail server (AdodbIndexClient).
# Reached = $false says that the catalog could not be read, which is not the same as no rows.
function Invoke-IndexProbe {
    param([Parameter(Mandatory = $true)][string] $Sql)

    $connection = $null
    $recordset = $null
    try {
        $connection = New-Object -ComObject 'ADODB.Connection'
        $connection.Open($CollatorConnectionString)
        $recordset = New-Object -ComObject 'ADODB.Recordset'
        $recordset.Open($Sql, $connection)

        $rows = @()
        while (-not $recordset.EOF -and $rows.Count -lt 1) {
            $rows += [string]$recordset.Fields.Item(0).Value
            $recordset.MoveNext()
        }

        return [pscustomobject]@{ Reached = $true; RowCount = $rows.Count; Error = $null }
    }
    catch {
        return [pscustomobject]@{ Reached = $false; RowCount = 0; Error = $_.Exception.Message }
    }
    finally {
        foreach ($o in @($recordset, $connection)) {
            if ($null -eq $o) { continue }
            try { if ($o.State -ne 0) { $o.Close() } } catch { }
            try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($o) } catch { }
        }
    }
}

# Counts every Outlook row of this user, by store: the first part of a row's path is the store, "<display name>($hash)".
# It can take a minute for 180,000 rows, hence its own time limit.
function Measure-MapiRows {
    $scope = Get-MapiScopeUrl
    $connection = $null
    $recordset = $null
    $perStore = @{}
    $total = 0
    try {
        $connection = New-Object -ComObject 'ADODB.Connection'
        $connection.CommandTimeout = $CountCommandTimeoutSeconds
        $connection.Open($CollatorConnectionString)
        $recordset = New-Object -ComObject 'ADODB.Recordset'
        $recordset.Open("SELECT System.ItemUrl FROM SystemIndex WHERE SCOPE='" + $scope + "'", $connection)
        while (-not $recordset.EOF) {
            $u = [string]$recordset.Fields.Item(0).Value
            $store = '<scope root>'
            if ($u.Length -gt $scope.Length) { $store = ($u.Substring($scope.Length) -split '/')[0] }
            if (-not $perStore.ContainsKey($store)) { $perStore[$store] = 0 }
            $perStore[$store]++
            $total++
            $recordset.MoveNext()
        }
        return [pscustomobject]@{ Reached = $true; Total = $total; PerStore = $perStore; Error = $null }
    }
    catch {
        return [pscustomobject]@{ Reached = $false; Total = 0; PerStore = @{}; Error = $_.Exception.Message }
    }
    finally {
        foreach ($o in @($recordset, $connection)) {
            if ($null -eq $o) { continue }
            try { if ($o.State -ne 0) { $o.Close() } } catch { }
            try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($o) } catch { }
        }
    }
}

# Whether there is any Outlook row of this user.
function Get-MapiProbeSql {
    return "SELECT TOP 1 System.ItemUrl FROM SystemIndex WHERE SCOPE='" + (Get-MapiScopeUrl) + "'"
}

function Read-IndexState {
    return [pscustomobject]@{
        TakenAt  = Get-Date
        Control  = Invoke-IndexProbe -Sql $ProbeControlSql
        Mapi     = Invoke-IndexProbe -Sql (Get-MapiProbeSql)
        Mail     = Invoke-IndexProbe -Sql $ProbeMailSql
        Count    = Measure-MapiRows
        Counters = Get-CatalogCounters
    }
}

function Show-IndexState {
    param($State, [string] $Label)
    Say ("  {0}: catalog reachable={1} anyRow={2} mapiRows={3} mailRows={4} outlookRowsTotal={5}" -f
        $Label, $State.Control.Reached, $State.Control.RowCount, $State.Mapi.RowCount, $State.Mail.RowCount, $State.Count.Total)
    foreach ($store in ($State.Count.PerStore.Keys | Sort-Object)) {
        Say ("    store {0}: {1} row(s)" -f $store, $State.Count.PerStore[$store])
    }
    $c = $State.Counters
    Say ("    catalog: status={0} pausedReason={1} items={2} queued={3} (incremental={4} notifications={5} highPriority={6})" -f
        $c.StatusName, $c.PausedReason, $c.NumberOfItems, $c.Queued, $c.Incremental, $c.Notifications, $c.HighPriority)
    foreach ($pair in @(@('control', $State.Control), @('mapi', $State.Mapi), @('mail', $State.Mail), @('count', $State.Count), @('counters', $State.Counters))) {
        if (-not $pair[1].Reached) { Say ("    {0} probe FAILED: {1}" -f $pair[0], $pair[1].Error) }
    }
}

function Write-PolicyValue {
    param([int] $Value)
    if (-not (Test-Path -LiteralPath $SearchPolicyKey)) {
        New-Item -Path $SearchPolicyKey -Force | Out-Null
        Say "  created $SearchPolicyKey"
    }

    $current = Get-PolicyValue
    if ($current -eq $Value) {
        Say "  already $SearchPolicyName = $Value"
        return
    }

    New-ItemProperty -Path $SearchPolicyKey -Name $SearchPolicyName -PropertyType DWord -Value $Value -Force | Out-Null
    Say "  set $SearchPolicyName = $Value"
}

function Restart-SearchService {
    $state = Get-WSearchState
    if ($state.StartMode -eq 'disabled') {
        throw @"
REFUSING TO CONTINUE: the Windows Search service is DISABLED on this guest.

That is not the state this testbed wants and this script will not work around it. A machine with
no indexer is not a store with no index frontier: outlook_health reports
index.provider = "unavailable: ..." and omits index.perStore entirely. Set WSearch back to
Automatic and start it, then run this again.
"@
    }

    Say '  restarting WSearch so it starts with the policy in place (restart, never disable)'
    Restart-Service -Name 'WSearch' -Force
    $waited = [System.Diagnostics.Stopwatch]::StartNew()
    while ($waited.Elapsed.TotalSeconds -lt 60 -and (Get-Service -Name 'WSearch').Status -ne 'Running') { Start-Sleep -Seconds 2 }
    Say ('  WSearch is now {0}' -f (Get-Service -Name 'WSearch').Status)
}

# Throws the catalog away and has Windows index again what is in scope, as the Rebuild button of Indexing Options does.
function Invoke-CatalogReset {
    Import-CrawlScopeInterop
    Say '  ISearchCatalogManager::Reset - the documented rebuild: the catalog is discarded and re-crawled'
    [OutlookAI.Testbed.SearchScope.CrawlScope]::ResetCatalog()
    Say '  reset requested. -Verify is what says it has finished, not a clock.'
}

# Waits until no Outlook row of this user is left, or until -Minutes have passed. A catalog that cannot be read throws,
# because "could not count" is not "none".
function Wait-OutlookRowsPurged {
    param([Parameter(Mandatory = $true)] [int] $Minutes)
    $waited = [System.Diagnostics.Stopwatch]::StartNew()
    while ($true) {
        $count = Measure-MapiRows
        if (-not $count.Reached) { throw "The catalog could not be read while waiting for the purge: $($count.Error)" }
        $counters = Get-CatalogCounters
        $elapsed = $waited.Elapsed.TotalMinutes
        Say ('    {0,4:N1} min: {1} Outlook row(s); catalog {2}, {3} queued' -f $elapsed, $count.Total, $counters.StatusName, $counters.Queued)
        if ($count.Total -eq 0) { return [pscustomobject]@{ Purged = $true; Remaining = 0; Minutes = $elapsed } }
        if ($elapsed -ge $Minutes) { return [pscustomobject]@{ Purged = $false; Remaining = $count.Total; Minutes = $elapsed } }
        Start-Sleep -Seconds 30
    }
}

# ---- The verdict (the help says what each means).
function Get-Verdict {
    param($First, $Second, $Scope, $PolicyValue, $Service, [int] $MinimumRows = 1)

    # Every question must have been answered: one that failed reports no rows, and UNINDEXED rests on no rows.
    foreach ($reading in @($First, $Second)) {
        foreach ($probe in @($reading.Control, $reading.Mapi, $reading.Mail, $reading.Count, $reading.Counters)) {
            if (-not $probe.Reached) { return 'NO-INDEXER' }
        }
    }
    if (-not $Scope.Reached) { return 'NO-INDEXER' }
    if ($Service.StartMode -eq 'disabled' -or -not $Service.IndexerRunning) { return 'NO-INDEXER' }

    if ($First.Control.RowCount -eq 0 -and $Second.Control.RowCount -eq 0) {
        # The catalog answers and holds nothing at all: it is being rebuilt, or it is empty.
        return 'SETTLING'
    }

    # The count of every row is a question of its own, a moment later: either one that sees a row has seen Outlook.
    $mapiFirst = ($First.Mapi.RowCount -gt 0 -or $First.Count.Total -gt 0)
    $mapiSecond = ($Second.Mapi.RowCount -gt 0 -or $Second.Count.Total -gt 0)
    $mailFirst = ($First.Mail.RowCount -gt 0)
    $mailSecond = ($Second.Mail.RowCount -gt 0)
    if ($mapiFirst -ne $mapiSecond -or $mailFirst -ne $mailSecond) { return 'SETTLING' }

    # The policy does not keep out what a rule brings in, so the service's own answer comes first. Kept out is: by a user
    # rule (2) or Group Policy rule (3) that the service reports, or by the policy when no rule says anything.
    $inScope = [bool]$Scope.Included
    $excluded = (-not $inScope) -and ($PolicyValue -eq 1 -or $Scope.Reason -eq 2 -or $Scope.Reason -eq 3)

    if (-not $mapiFirst -and -not $mailFirst) {
        if ($excluded) { return 'UNINDEXED' }
        if (-not $inScope) { return 'NOT-IN-SCOPE' }
        return 'SETTLING'
    }

    # Rows are there although no rule brings Outlook in, or the policy is set: they are from a crawl before that.
    if (-not $inScope -or $PolicyValue -eq 1) { return 'SETTLING' }

    # Indexed only when the crawl is done. At the end of one the catalog goes idle in the same minute in which its queue
    # is empty and the number of rows stops changing.
    if ($First.Count.Total -ne $Second.Count.Total) { return 'SETTLING' }
    if ($Second.Count.Total -lt $MinimumRows) { return 'SETTLING' }
    if ($Second.Counters.Queued -gt 0) { return 'SETTLING' }
    if ($Second.Counters.Status -ne 0) { return 'SETTLING' }
    return 'INDEXED'
}

# ---- The self-test. Uses no registry and no service.
function Invoke-SelfTest {
    Start-SelfTest
    function New-Probe([bool] $Reached, [int] $Rows) { [pscustomobject]@{ Reached = $Reached; RowCount = $Rows; Error = $null } }
    function New-Reading([int] $Control = 1, [int] $Mapi = 0, [int] $Mail = 0, [bool] $Reached = $true, [int] $Total = -1, [int] $Queued = 0, [int] $Status = 0) {
        if ($Total -lt 0) { $Total = $Mapi }
        [pscustomobject]@{
            TakenAt  = Get-Date
            Control  = (New-Probe $Reached $Control)
            Mapi     = (New-Probe $true $Mapi)
            Mail     = (New-Probe $true $Mail)
            Count    = [pscustomobject]@{ Reached = $true; Total = $Total; PerStore = @{}; Error = $null }
            Counters = [pscustomobject]@{ Reached = $true; Status = $Status; StatusName = 'synthetic'; Queued = $Queued }
        }
    }
    function New-Scope([bool] $Included, [int] $Reason, [bool] $Reached = $true) { [pscustomobject]@{ Reached = $Reached; Included = $Included; Reason = $Reason } }
    $ok = [pscustomobject]@{ StartMode = 'automatic'; Status = 'Running'; IndexerRunning = $true }
    $off = [pscustomobject]@{ StartMode = 'disabled'; Status = 'Stopped'; IndexerRunning = $false }
    $noRule = New-Scope $false 0
    $inUser = New-Scope $true 2
    $outUser = New-Scope $false 2
    $outPolicy = New-Scope $false 3

    $cases = @(
        @('no rule, no policy, no rows', (New-Reading), (New-Reading), $noRule, $null, $ok, 1, 'NOT-IN-SCOPE'),
        @('no rule, policy=1, no rows (the unindexed guest)', (New-Reading), (New-Reading), $noRule, 1, $ok, 1, 'UNINDEXED'),
        @('policy=1, and the count sees a row that the probe a moment before it did not', (New-Reading), (New-Reading 1 0 0 $true 1), $outPolicy, 1, $ok, 1, 'SETTLING'),
        @('the same in both readings', (New-Reading 1 0 0 $true 1), (New-Reading 1 0 0 $true 1), $outPolicy, 1, $ok, 1, 'SETTLING'),
        @('no rule and no policy, and the count sees a row', (New-Reading), (New-Reading 1 0 0 $true 1), $noRule, $null, $ok, 1, 'SETTLING'),
        @('user exclude rule, no policy, no rows', (New-Reading), (New-Reading), $outUser, $null, $ok, 1, 'UNINDEXED'),
        @('policy exclusion reported by the service, no rows', (New-Reading), (New-Reading), $outPolicy, 1, $ok, 1, 'UNINDEXED'),
        @('included, no rows yet', (New-Reading), (New-Reading), $inUser, $null, $ok, 1, 'SETTLING'),
        @('policy=1, but a user rule brings Outlook in, no rows', (New-Reading), (New-Reading), $inUser, 1, $ok, 1, 'SETTLING'),
        @('policy=1, but a user rule brings Outlook in, rows', (New-Reading 1 1 1), (New-Reading 1 1 1), $inUser, 1, $ok, 1, 'SETTLING'),
        @('included, rows, same count, queues empty', (New-Reading 1 1 1 $true 20150), (New-Reading 1 1 1 $true 20150), $inUser, 0, $ok, 20000, 'INDEXED'),
        @('included, rows, count still moving', (New-Reading 1 1 1 $true 14186), (New-Reading 1 1 1 $true 20150), $inUser, $null, $ok, 1, 'SETTLING'),
        @('included, rows, same count, items still queued', (New-Reading 1 1 1 $true 20150), (New-Reading 1 1 1 $true 20150 12), $inUser, $null, $ok, 1, 'SETTLING'),
        @('included, rows, same count, nothing queued, catalog not IDLE yet', (New-Reading 1 1 1 $true 20030), (New-Reading 1 1 1 $true 20030 0 5), $inUser, $null, $ok, 1, 'SETTLING'),
        @('a finished crawl of the corpus (20,030 rows, IDLE)', (New-Reading 1 1 1 $true 20030 0 0), (New-Reading 1 1 1 $true 20030 0 0), $inUser, 0, $ok, 20000, 'INDEXED'),
        @('included, rows, stable but below the minimum', (New-Reading 1 1 1 $true 145), (New-Reading 1 1 1 $true 145), $inUser, $null, $ok, 20000, 'SETTLING'),
        @('rows present under a policy exclusion (not purged yet)', (New-Reading 1 1 1), (New-Reading 1 1 1), $outPolicy, 1, $ok, 1, 'SETTLING'),
        @('rows present under a user exclusion (not purged yet)', (New-Reading 1 1 1), (New-Reading 1 1 1), $outUser, $null, $ok, 1, 'SETTLING'),
        @('rows present, no rule at all (a removed rule)', (New-Reading 1 1 1), (New-Reading 1 1 1), $noRule, $null, $ok, 1, 'SETTLING'),
        @('readings disagree (crawl moving)', (New-Reading 1 0 0), (New-Reading 1 1 1), $inUser, $null, $ok, 1, 'SETTLING'),
        @('a probe did not reach the catalog', (New-Reading 1 0 0 $false), (New-Reading), $noRule, 1, $ok, 1, 'NO-INDEXER'),
        @('the scope view did not reach the service', (New-Reading), (New-Reading), (New-Scope $false 0 $false), 1, $ok, 1, 'NO-INDEXER'),
        @('service disabled', (New-Reading), (New-Reading), $noRule, 1, $off, 1, 'NO-INDEXER'),
        @('empty catalog (rebuilding)', (New-Reading 0), (New-Reading 0), $noRule, 1, $ok, 1, 'SETTLING')
    )
    foreach ($c in $cases) {
        $got = Get-Verdict -First $c[1] -Second $c[2] -Scope $c[3] -PolicyValue $c[4] -Service $c[5] -MinimumRows $c[6]
        Assert-SelfTestEqual $c[0] $c[7] $got
    }

    # A service that has just started fails its first questions.
    $tries = @{ Count = 0 }
    $answer = Invoke-ServiceQuestion { $tries.Count++; if ($tries.Count -lt 3) { throw 'not yet' }; 'included' } 0
    Assert-SelfTestEqual 'a question that fails twice is asked a third time' 'included' $answer
    Assert-SelfTestThrows 'one that fails three times says so' { Invoke-ServiceQuestion { throw 'the service is gone' } 0 } 'the service is gone'
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($PSCommandPath, [ref] $null, [ref] $null)
    foreach ($name in @('Get-ScopeView', 'Get-CatalogCounters')) {
        $asker = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $name }, $true)
        $asks = @($asker.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'Invoke-ServiceQuestion' }, $true))
        Assert-SelfTestEqual "$name asks so" 1 $asks.Count
    }

    # Nothing here may write the crawl scope's registry keys: only the API may. Looks at every line but the comments.
    $writers = '(New-ItemProperty|Set-ItemProperty|New-Item\b|Remove-ItemProperty|Remove-Item\b|Rename-ItemProperty)'
    $targets = '(WorkingSetRules|SearchRoots|DefaultRules|CrawlScopeManager|CsmRoot|\$rule\.KeyPath)'
    $offending = @()
    $n = 0
    foreach ($line in [IO.File]::ReadAllLines($PSCommandPath)) {
        $n++
        $t = $line.Trim()
        if ($t.StartsWith('#') -or $t.StartsWith('Say ') -or $t.StartsWith("'") -or $t.StartsWith('$targets') -or $t.StartsWith('$writers')) { continue }
        if ($t -match $writers -and $t -match $targets) { $offending += "line ${n}: $t" }
    }
    Assert-SelfTestEqual 'no write cmdlet in this file targets the crawl scope manager''s registry keys' '' ($offending -join '; ')

    # Every command this file calls must exist, here or in PowerShell. A call to a function that is gone fails only in the
    # run that makes it.
    $defined = @{}
    foreach ($fd in $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true)) { $defined[$fd.Name] = $true }
    $unknown = @()
    foreach ($cmd in $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true)) {
        $name = $cmd.GetCommandName()
        if (-not $name -or $defined.ContainsKey($name)) { continue }
        if (Get-Command -Name $name -ErrorAction SilentlyContinue) { continue }
        $unknown += "$name (line $($cmd.Extent.StartLineNumber))"
    }
    Assert-SelfTestEqual "every command this file calls exists ($($defined.Count) functions defined here)" '' (@($unknown | Select-Object -Unique) -join ', ')

    # The order of taking Outlook out: the rule, the wait, and only then the policy and the restart (see the help). Looks
    # in the block that prints the heading of that part.
    $heading = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq 'Say' -and $n.CommandElements.Count -eq 2 -and $n.CommandElements[1].Extent.Text -eq "'== Execute: taking Outlook OUT of the index =='" }, $true)
    $block = $heading
    while ($block -and -not ($block -is [System.Management.Automation.Language.StatementBlockAst])) { $block = $block.Parent }
    $wantedOrder = @('Set-MapiScopeRule', 'Wait-OutlookRowsPurged', 'Write-PolicyValue', 'Restart-SearchService')
    $seen = @()
    if ($block) {
        foreach ($cmd in ($block.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true) | Sort-Object { $_.Extent.StartOffset })) {
            $name = $cmd.GetCommandName()
            if ($wantedOrder -contains $name -and $seen -notcontains $name) { $seen += $name }
        }
    }
    Assert-SelfTestEqual 'the exclusion runs the rule, the wait for the purge, the policy and the restart, in that order' $wantedOrder $seen

    # The verdict has to rest on the service and the scope as they are at that reading. So the loop reads both again
    # before it calls Get-Verdict.
    $loop = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.WhileStatementAst] -and $n.Body.Find({ param($m) $m -is [System.Management.Automation.Language.CommandAst] -and $m.GetCommandName() -eq 'Get-Verdict' }, $true) }, $true)
    $loopOrder = @()
    if ($loop) {
        foreach ($cmd in ($loop.Body.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true) | Sort-Object { $_.Extent.StartOffset })) {
            $name = $cmd.GetCommandName()
            if (@('Read-IndexState', 'Get-ScopeView', 'Get-WSearchState', 'Get-Verdict') -contains $name) { $loopOrder += $name }
        }
    }
    Assert-SelfTestEqual 'each reading re-reads the scope and the service before the verdict' @('Read-IndexState', 'Get-ScopeView', 'Get-WSearchState', 'Get-Verdict') $loopOrder

    # Compiles the interop with this PowerShell's own compiler. Each interface must have the IID, and each method the slot,
    # that SearchCrawlScope.cs says for it (":<line in SearchAPI.h> slot <n>"). T1/SearchCrawlScopeInteropTests holds
    # those to SearchAPI.h itself.
    $interopIsHere = Test-Path -LiteralPath $InteropPath
    Assert-SelfTestTrue "SearchCrawlScope.cs is staged beside this script: $InteropPath" $interopIsHere
    if ($interopIsHere) {
        try {
            Import-CrawlScopeInterop
            $lines = [IO.File]::ReadAllLines($InteropPath)
            $asm = [OutlookAI.Testbed.SearchScope.CrawlScope].Assembly
            $interfaces = @($asm.GetTypes() | Where-Object { $_.IsInterface -and $_.Namespace -eq 'OutlookAI.Testbed.SearchScope' })
            $perMethodSlot = [bool]([System.Runtime.InteropServices.Marshal].GetMethod('GetComSlotForMethodInfo'))
            $checked = 0
            $bad = @()
            # The IIDs stand here as well, so that a wrong edit in SearchCrawlScope.cs does not pass. From SearchAPI.h
            # of the Windows SDK 10.0.26100.0.
            $pinned = @{
                'ISearchManager'           = 'AB310581-AC80-11D1-8DF3-00C04FB6EF69'   # SearchAPI.h:5428
                'ISearchCatalogManager'    = 'AB310581-AC80-11D1-8DF3-00C04FB6EF50'   # SearchAPI.h:3763
                'ISearchCrawlScopeManager' = 'AB310581-AC80-11D1-8DF3-00C04FB6EF55'   # SearchAPI.h:2720
                'ISearchRoot'              = '04C18CCF-1F57-4CBD-88CC-3900F5195CE3'   # SearchAPI.h:2018
                'IEnumSearchRoots'         = 'AB310581-AC80-11D1-8DF3-00C04FB6EF52'   # SearchAPI.h:2333
                'ISearchScopeRule'         = 'AB310581-AC80-11D1-8DF3-00C04FB6EF53'   # SearchAPI.h:2467
                'IEnumSearchScopeRules'    = 'AB310581-AC80-11D1-8DF3-00C04FB6EF54'   # SearchAPI.h:2584
            }
            if ([guid][OutlookAI.Testbed.SearchScope.SearchApiGuids]::CLSID_CSearchManager -ne [guid]'7D096C5F-AC08-4F1F-BEB7-5C22C517CE39') { $bad += 'CLSID_CSearchManager is not SearchAPI.h:6057' }
            if ([guid][OutlookAI.Testbed.SearchScope.SearchApiGuids]::CLSID_CSearchRoot -ne [guid]'30766BD2-EA1C-4F28-BF27-0B44E2F68DB7') { $bad += 'CLSID_CSearchRoot is not SearchAPI.h:6065' }
            foreach ($t in $interfaces) {
                if (-not $pinned.ContainsKey($t.Name)) { $bad += "$($t.Name): an interface this check does not pin"; continue }
                if ($t.GUID -ne [guid]$pinned[$t.Name]) { $bad += "$($t.Name): IID $($t.GUID) is not $($pinned[$t.Name]) (SearchAPI.h)" }
                $start = ($lines | Select-String ('public interface ' + $t.Name + '\s*$')).LineNumber
                $cited = @{}
                for ($i = $start; $i -lt $lines.Count; $i++) {
                    if ($lines[$i] -match '^\s*\}') { break }
                    if ($lines[$i] -match '\[PreserveSig\]\s+int\s+(\w+)\(') {
                        $name = $Matches[1]
                        if ((($lines[$i], $lines[$i + 1]) -join ' ') -match '//\s*:(\d+)\s+slot\s+(\d+)') { $cited[$name] = [int]$Matches[2] }
                    }
                }
                $methods = @($t.GetMethods() | Sort-Object MetadataToken)
                $startSlot = [System.Runtime.InteropServices.Marshal]::GetStartComSlot($t)
                if ($startSlot -ne 3) { $bad += "$($t.Name): the CLR starts it at slot $startSlot, not 3 (IUnknown)" }
                for ($k = 0; $k -lt $methods.Count; $k++) {
                    $m = $methods[$k]
                    $checked++
                    $slot = $startSlot + $k
                    if ($perMethodSlot) { $slot = [System.Runtime.InteropServices.Marshal]::GetComSlotForMethodInfo($m) }
                    if (-not $cited.ContainsKey($m.Name)) { $bad += "$($t.Name).$($m.Name): no ':<line> slot <n>' citation" }
                    elseif ($cited[$m.Name] -ne $slot) { $bad += "$($t.Name).$($m.Name): the CLR puts it in slot $slot, the file cites slot $($cited[$m.Name])" }
                }
            }
            $how = 'metadata order from GetStartComSlot'
            if ($perMethodSlot) { $how = 'Marshal.GetComSlotForMethodInfo' }
            if ($interfaces.Count -ne 7) { $bad += "expected 7 interfaces in the interop, found $($interfaces.Count)" }
            Assert-SelfTestEqual ('the interop compiles, and every IID and slot of its {0} interfaces and {1} methods is the one cited ({2})' -f $interfaces.Count, $checked, $how) '' ($bad -join '; ')
        }
        catch { Assert-SelfTestEqual 'the interop compiles and can be read' '' $_.Exception.Message }
    }

    exit (Complete-SelfTest)
}

# ---- The run.
if ($SelfTest) { Invoke-SelfTest }

Assert-Bitness $BitnessWhy

if (-not ($Execute -or $Verify -or $Enable)) {
    Say 'DRY RUN. Nothing is written. This is what -Execute would do:'
    Say ''
    Say '  1. AddUserScopeRule(mapi16://{SID}/, EXCLUDE) + SaveAll            the Crawl Scope Manager API'
    Say "  2. wait up to -PurgeMinutes ($PurgeMinutes) for the indexer to purge old Outlook rows, before 3 and 4"
    Say "  3. $SearchPolicyKey\$SearchPolicyName = 1             policy: prevent indexing Outlook"
    Say '  4. restart WSearch (never disable it)'
    Say '  5. with -RebuildCatalog: ISearchCatalogManager::Reset (instead of the wait in 2)'
    Say ''
    Say '  and with -Enable -Execute, the inverse: policy = 0, AddRoot (if missing) + AddUserScopeRule(INCLUDE)'
    Say '  + SaveAll, restart WSearch. Then the same verification -Verify runs on its own.'
    Say ''
    Say 'Re-run with -Execute to exclude, -Enable -Execute to include, or -Verify to probe only.'
    return
}

Assert-TestbedGuestIdentity -Why $GuestGuardWhy

if ($Execute -or $Enable) {
    if (-not $Execute) { throw '-Enable writes nothing without -Execute. Run -Enable -Execute, or -Verify to look.' }
    Assert-Elevated $ElevatedWhy
    Assert-OutlookNotRunning $OutlookRunningWhy

    $service = Get-WSearchState
    Say ('== Windows Search: startMode={0} status={1} indexerRunning={2} ==' -f
        $service.StartMode, $service.Status, $service.IndexerRunning)

    if ($Enable) {
        Say '== Execute (-Enable): putting Outlook IN the index =='
        Write-PolicyValue -Value 0
        # The restart makes Windows Search start with the policy at 0. Whether it would see the change without one has not been
        # measured, so the restart stays until somebody tries it on a guest. The rule comes last, so no restart follows it.
        Restart-SearchService
        Set-MapiScopeRule -Include $true
        Assert-ScopeIs -Included $true
    }
    else {
        Say '== Execute: taking Outlook OUT of the index =='
        # The order matters: the restart ends the removal of the rows for good (see the help).
        Set-MapiScopeRule -Include $false
        Assert-ScopeIs -Included $false
        $before = Measure-MapiRows
        if (-not $before.Reached) { throw "The catalog could not be read to see whether Outlook rows need purging: $($before.Error)" }
        if ($before.Total -eq 0) {
            Say '  no Outlook row in the catalog: nothing to purge'
        }
        elseif ($RebuildCatalog) {
            Say ('  {0} Outlook row(s) in the catalog; -RebuildCatalog resets it below instead of waiting for the purge' -f $before.Total)
        }
        else {
            Say ('  {0} Outlook row(s) crawled before the exclusion. Waiting up to {1} min for the indexer to purge them' -f $before.Total, $PurgeMinutes)
            Say '  itself - BEFORE the policy and the service restart, which is the order that lets it.'
            $purge = Wait-OutlookRowsPurged -Minutes $PurgeMinutes
            if (-not $purge.Purged) {
                Say ''
                Say ('  STOPPING: {0} Outlook row(s) are still in the catalog after {1:N1} min. Neither the policy nor the' -f $purge.Remaining, $purge.Minutes)
                Say '  restart has been done, so nothing here stops the purge from finishing: re-run -Execute later'
                Say '  (it is idempotent), or -Execute -RebuildCatalog to discard the catalog instead.'
                exit 1
            }
            Say ('  purged by the indexer itself: 0 Outlook rows {0:N1} min after the rule' -f $purge.Minutes)
        }
        Write-PolicyValue -Value 1
        Restart-SearchService
        Assert-ScopeIs -Included $false
    }

    if ($RebuildCatalog) { Invoke-CatalogReset }
}

# ---- Verification, after -Execute as well as alone: what was written does not say what the index holds.
Say ''
Say '== Verify =='

$service = Get-WSearchState
Say ('  WSearch: startMode={0} status={1} indexerRunning={2}' -f
    $service.StartMode, $service.Status, $service.IndexerRunning)

$policy = Get-PolicyValue
if ($null -eq $policy) { Say "  policy ${SearchPolicyName}: ABSENT" }
else { Say "  policy ${SearchPolicyName}: $policy" }

$scopeView = Get-ScopeView
Say ('  scope URL for this account: {0}' -f $scopeView.Url)
if ($scopeView.Reached) {
    Say ('  the service says: included={0} reason={1}' -f $scopeView.Included, $scopeView.ReasonName)
    foreach ($r in $scopeView.Rules) { Say ('    rule (service): {0} included={1} default={2}' -f $r.Url, $r.Included, $r.IsDefault) }
    foreach ($r in $scopeView.Roots) { Say ('    root (service): {0} providesNotifications={1}' -f $r.Url, $r.ProvidesNotifications) }
    if ($scopeView.Rules.Count -eq 0 -and $scopeView.Reason -eq 2 -and -not $scopeView.Included) {
        # EnumerateScopeRules leaves a user rule for mapi16 out once it excludes.
        Say '    EnumerateScopeRules lists no mapi rule - it omits an excluding user rule; the reason'
        Say '    USER above, and the registry below, are the evidence that the rule is there'
    }
    elseif ($scopeView.Rules.Count -eq 0) { Say '    no mapi rule of any kind in the service' }
}
else { Say ('  the service''s scope view could NOT be read: {0}' -f $scopeView.Error) }

$registryRules = Get-MapiRegistryRules
foreach ($r in $registryRules) {
    Say ('    registry (read-only): {0}\{1} include={2} suppress={3} default={4} policy={5} thisAccount={6}' -f
        $r.Container, $r.KeyName, $r.Include, $r.Suppress, $r.Default, $r.Policy, $r.IsThisUser)
}

Say ''
Say '  Probing the CATALOG. Two readings, so "not indexed" can be told apart from "not indexed yet".'
Say ('  Second reading in {0} minute(s). INDEXED needs at least {1} Outlook row(s).' -f $SettleMinutes, $MinimumOutlookRows)
if ($WaitMinutes -gt 0) {
    if ($SettleMinutes -lt 1) { throw '-WaitMinutes needs -SettleMinutes of at least 1: it keeps taking readings that far apart.' }
    Say ('  -WaitMinutes {0}: while the verdict is SETTLING, keep reading every {1} minute(s) until it is an answer.' -f $WaitMinutes, $SettleMinutes)
}

$first = Read-IndexState
Show-IndexState -State $first -Label 'reading 1'
$waited = [System.Diagnostics.Stopwatch]::StartNew()
$readingNumber = 1

while ($true) {
    if ($SettleMinutes -gt 0) { Start-Sleep -Seconds ($SettleMinutes * 60) }
    $readingNumber++
    $second = Read-IndexState
    Show-IndexState -State $second -Label "reading $readingNumber"
    # Read again with every reading: a run that waits twenty minutes must not judge by the scope of its first minute.
    $scopeView = Get-ScopeView
    # The service too. Right after a restart of the guest it can read as stopped, and the first question starts it.
    $serviceNow = Get-WSearchState
    if ($serviceNow.Status -ne $service.Status -or $serviceNow.IndexerRunning -ne $service.IndexerRunning) {
        Say ('    WSearch is now: startMode={0} status={1} indexerRunning={2}' -f $serviceNow.StartMode, $serviceNow.Status, $serviceNow.IndexerRunning)
    }
    $service = $serviceNow
    $verdict = Get-Verdict -First $first -Second $second -Scope $scopeView -PolicyValue $policy -Service $service -MinimumRows $MinimumOutlookRows
    if ($verdict -ne 'SETTLING' -or $WaitMinutes -le 0 -or $waited.Elapsed.TotalMinutes -ge $WaitMinutes) { break }
    Say ("    SETTLING at reading {0}, {1:N1} min in - reading again in {2} minute(s)" -f $readingNumber, $waited.Elapsed.TotalMinutes, $SettleMinutes)
    $first = $second
}
if ($WaitMinutes -gt 0) {
    Say ("  waited {0:N1} min over {1} readings; the verdict below is from the last two" -f $waited.Elapsed.TotalMinutes, $readingNumber)
}

Say ''
Say "  VERDICT: $verdict"
Say ''

switch ($verdict) {
    'UNINDEXED' {
        Say '  The catalog is alive and answering, and holds no Outlook row for this account.'
        Say '  That is the shape the tests of this guest want: the scoped frontier probe RUNS and'
        Say '  returns nothing, so the check of new mail reads seven days back, and a search over'
        Say '  a mailbox with mail in it is refused with its reason.'
        Say ''
        Say '  CONFIRM IT THROUGH THE PRODUCT: outlook_health''s index.perStore[] must list every store'
        Say '  with inLocalIndex:false and no newestIndexedUtc, index.provider must NOT start with'
        Say '  "unavailable", and index.wSearchStartMode must still say "automatic".'
        if ($scopeView.Reason -eq 0 -and @($scopeView.Rules).Count -eq 0) {
            Say ''
            Say '  CAVEAT - ONLY THE POLICY IS EXCLUDING: the service holds no rule of any kind for this'
            Say '  account''s Outlook scope. On a guest that was never indexed the policy alone does keep a'
            Say '  non-elevated Outlook from registering itself. But it is not a crawl-scope rule, so it'
            Say '  neither excludes nor purges a scope that anything else includes.'
            Say '  Run -Execute to add the user EXCLUDE rule the service itself reports.'
        }
    }
    'NOT-IN-SCOPE' {
        Say '  NOT AN ANSWER, AND WAITING WILL NOT MAKE IT ONE. The catalog is alive, holds no Outlook'
        Say '  row, nothing excludes Outlook - and the service reports this account''s Outlook scope as'
        Say '  outside the crawl. On OutlookAI-Indexed that is a FAILURE: run -Enable -Execute.'
        Say '  (Outlook adds this rule itself only when it runs NOT ELEVATED; every'
        Say '  Outlook the testbed starts through a RunLevel Highest task is elevated.)'
    }
    'INDEXED' {
        Say '  Outlook IS indexed on this guest and the crawl has finished: the same row count on both'
        Say '  readings and nothing queued. Correct for OutlookAI-Indexed; wrong for'
        Say '  OutlookAI-Unindexed (run -Execute there).'
    }
    'SETTLING' {
        Say '  NOT AN ANSWER. A crawl is still running (the count moved or items are queued), or an'
        Say '  exclusion landed after a crawl and the old rows are still there, or the scope is included'
        Say '  and nothing has been crawled yet. The crawl needs Outlook RUNNING and NOT ELEVATED.'
        if ($policy -eq 1 -and $scopeView.Included) {
            Say '  Here the policy keeps Outlook out while a rule still brings it in, and the policy does not'
            Say '  undo a rule. Waiting does not change that: run -Execute.'
        }
        Say '  Wait and re-run -Verify. Rows under an exclusion go only if nothing restarts the service'
        Say '  while the indexer purges them; rows that outlived a restart: -Execute -RebuildCatalog.'
    }
    'NO-INDEXER' {
        Say '  THIS IS A FAILURE, not a quiet success, and it is the one that looks like one. There is'
        Say '  no working index here: OutlookAI then refuses every search because the index'
        Say '  cannot be read, and outlook_health leaves index.perStore out. Set WSearch back to'
        Say '  Automatic, start it, and run this again.'
    }
}

Say ''
Say 'THE REGISTRY IS NOT THE ANSWER, AND NEITHER IS THIS SCRIPT. The verdict above is a statement'
Say 'about the service and the catalog at two moments. The statement the live tier rests on is'
Say 'outlook_health''s index.perStore[], read on BOTH guests and compared - one showing'
Say 'inLocalIndex:true with a frontier, the other inLocalIndex:false with none.'

if ($Enable) {
    if ($verdict -eq 'INDEXED' -or $verdict -eq 'SETTLING') { exit 0 }
    exit 1
}
if ($Execute) {
    if ($verdict -eq 'UNINDEXED' -or $verdict -eq 'SETTLING') { exit 0 }
    exit 1
}
if ($verdict -eq 'INDEXED' -or $verdict -eq 'UNINDEXED') { exit 0 }
exit 1
