<#
    RECOVERED ARTEFACT. This is the driver that produced the sweep and frame numbers now quoted
    in Docs/magic-numbers.md and Docs/autonomous-session-log.md. It existed only on the guest, at
    C:\OutlookAI-Q5\guest-measure.ps1, and was pulled back to the host on 2026-08-24 during the
    recovery that also found the corpus manifest. It is committed here so that never depends on
    one machine again.

    Changed from the guest copy, and nothing else:
      * the header comment, which described the EARLIER 40,000-item build and said every item was
        dated roughly now. That was true of the run it was written for and is false of the corpus
        it actually measured;
      * the store display name, which was hard-coded twice, is now a parameter;
      * its stdio client, which is Testbed/guest/McpStdioClient.ps1 since 2026-11-18 (Q154), the
        one the guest scripts share and the shape this script proved: the same requests under the
        same ids, every line sent and read in -OutFile as before, and a server that has not exited
        20 s after its input closed still killed;
      * the store is addressed by ID (2026-11-20): -Store is looked up through list_accounts, by display
        name, and a name that matches no store, or more than one, is written down;
      * its two full scans are gone with the search mode they measured (question 260, 2026-12-26).

    WHERE IT MEANS WHAT IT SAYS (2026-10-03, D101 follow-up). Its sweeps are UNSCOPED freshness
    sweeps, and a sweep reads each store's default folders from that store's INDEX FRONTIER
    forward - the seven-day fallback below applies only to a store the index does not hold. So it
    measures sweep cost only against an UNINDEXED corpus store, as on the run it was written for.
    Against an indexed one - Corpus A on OutlookAI-Indexed - the sweeps read the minutes since the
    frontier, which is next to nothing, and the shipped sweep never walks a stand-in folder at all:
    use Measure-SweepCost.ps1 there, which times the stand-ins directly and says that it does.

    Runs INSIDE the guest console session, Windows PowerShell 5.1. Reach session 1 with
    Register-InteractiveTask.ps1 - Outlook can never finish starting in session 0, and this script
    spawns the MCP server, which spawns a COM host, which attaches to Outlook.

    WHAT IT MEASURES, against the corpus whose parameters are in Testbed/testbed.json
    (vm2 / 7777 / 2026-08-19 / 20000):

      * four freshness sweeps - one with a term, one filter-only, one immediate repeat to see the
        10 s cache, one with a term that matches nothing. The unindexed store has no index
        frontier, so the sweep takes the seven-day fallback window, which this corpus fills with
        1,612 items across four folders - enough that the 200-per-folder cap engages. That is
        the shape a sweep budget has to survive. Since question 260 (2026-12-28) a search over a
        store the index does not hold is refused after its sweep: the reply then has no `sweep`
        block, the SWEEP line reads empty, and WALL and the frame high-water are the measurement.
      * the COM host's frame high-water, before and after, off outlook_health.

    WHAT IT PRODUCED, 2026-08-19, so a re-run can be compared rather than merely read:
      sweeps      13,624 / 11,818 / 10,652 / 11,889 ms, itemsSeen 758 on all four
      frame       572 bytes at start, 10,734,599 bytes after the sweeps (limit 67,108,864)
      index       perStore = Outlook Data File False   <- the store is OUT of the index, as intended

    Output is JSON Lines at -OutFile with `###` marker lines a human reads. It is measurement data
    about one machine: it belongs in the gitignored fixtures directory, never in this repository.
    Tools/Checks/check-measurement-privacy.ps1 fails a build if one lands.
#>

param(
    [string]$ServerExe = 'C:\OutlookAI-Q5\server\OutlookAI.McpServer.exe',
    [string]$OutFile   = 'C:\OutlookAI-Q5\measure.jsonl',
    [string]$Store     = 'Outlook Data File',
    [int]$ReplyTimeoutSeconds = 600
)

$ErrorActionPreference = 'Stop'
Remove-Item $OutFile -Force -ErrorAction SilentlyContinue

# The stdio client the guest scripts share (Testbed/guest/McpStdioClient.ps1, Q154): every line it sends and reads
# is appended to -OutFile, as this script's own client did.
. (Join-Path $PSScriptRoot 'McpStdioClient.ps1')
$session = $null

function Call { param([int]$Id, [string]$Tool, $CallArgs, [string]$Label)
    Add-Content -Path $OutFile -Value "### CASE $Id : $Label"
    $sw = [Diagnostics.Stopwatch]::StartNew()
    $r = Invoke-McpToolCall -Session $session -Tool $Tool -Arguments $CallArgs -Id $Id
    $sw.Stop()
    Add-Content -Path $OutFile -Value "### WALL $Id : $($sw.ElapsedMilliseconds) ms"
    return $r
}
function NoteSweep { param($Reply, [int]$Id)
    try {
        $d = $Reply.result.content[0].text | ConvertFrom-Json
        $s = $d.sweep
        Add-Content -Path $OutFile -Value ("### SWEEP {0} : performed={1} elapsedMs={2} foldersSwept={3} itemsSeen={4} cached={5} bodiesCapped={6} err={7}" -f `
            $Id, $s.performed, $s.elapsedMs, $s.foldersSwept, $s.itemsSeen, $s.cached, $s.itemsBodyCapped, ($s.error -replace '\s+',' '))
        Add-Content -Path $OutFile -Value ("### TOP   {0} : error={1} reason={2} hits={3}" -f $Id, $d.error, $d.reason, $d.hits.Count)
    } catch { Add-Content -Path $OutFile -Value "### SWEEP $Id : unreadable" }
}
function NoteHealth { param($Reply, [string]$When)
    try {
        $h = $Reply.result.content[0].text | ConvertFrom-Json
        $c = $h.outlook.comHost
        Add-Content -Path $OutFile -Value ("### METER {0} : largest={1} limit={2} refused={3} restarts={4} state={5}" -f `
            $When, $c.largestFrameBytes, $c.frameLimitBytes, $c.framesRefusedTooLarge, $c.restartCount, $h.outlook.state)
        Add-Content -Path $OutFile -Value ("### INDEX {0} : perStore={1}" -f $When, ((($h.index.perStore) | ForEach-Object { "$($_.store)=$($_.inLocalIndex)" }) -join ' '))
    } catch { Add-Content -Path $OutFile -Value "### METER $When : unreadable" }
}

try {
    # initialize as request 1, then the initialized notification.
    $session = Start-McpStdioServer -ServerExe $ServerExe -ClientName 'measure' -TimeoutSeconds $ReplyTimeoutSeconds -Transcript $OutFile

    $wid = 100; $ok = $false; $until = (Get-Date).AddMinutes(5)
    while ((Get-Date) -lt $until) {
        $h = Invoke-McpRequest -Session $session -Method 'tools/call' -Id $wid -Params @{ name = 'outlook_health'; arguments = @{} }
        try { if (($h.result.content[0].text | ConvertFrom-Json).outlook.comConnected) { $ok = $true } } catch { }
        if ($ok) { break }
        $wid++; Start-Sleep -Seconds 10
    }
    Add-Content -Path $OutFile -Value "### COM connected: $ok"
    NoteHealth (Call -Id 9 -Tool 'outlook_health' -CallArgs @{} -Label 'baseline') 'start'

    # Stores are addressed by ID: list_folders refuses a name. The store is the one list_accounts calls -Store.
    $storeId = $null
    $acc = Call -Id 8 -Tool 'list_accounts' -CallArgs @{} -Label 'store inventory'
    try {
        $named = @((($acc.result.content[0].text | ConvertFrom-Json).stores) | Where-Object { $_.displayName -eq $Store })
        if ($named.Count -eq 1) { $storeId = $named[0].storeId }
        Add-Content -Path $OutFile -Value ("### STORE : '{0}' names {1} store(s)" -f $Store, $named.Count)
    } catch { Add-Content -Path $OutFile -Value '### STORE : unreadable' }

    if ($storeId) {
        $fl = Call -Id 10 -Tool 'list_folders' -CallArgs @{ store_id = $storeId } -Label 'folder inventory'
        try {
            $d = $fl.result.content[0].text | ConvertFrom-Json
            foreach ($f in ($d.stores[0].folders | Where-Object { $_.items -gt 0 })) {
                Add-Content -Path $OutFile -Value ("### FOLDER : {0} items={1} unread={2}" -f $f.path, $f.items, $f.unread)
            }
        } catch { Add-Content -Path $OutFile -Value '### FOLDER : unreadable' }
    }

    # The sweep. A term-bearing search, then a filter-only one, then a repeat to see the cache.
    # Waits between runs so the 10 s sweep cache cannot serve a stale answer as a fast one.
    NoteSweep (Call -Id 20 -Tool 'search' -CallArgs @{ query = 'corpus'; top = 20 } -Label 'sweep, term') 20
    Start-Sleep -Seconds 12
    NoteSweep (Call -Id 21 -Tool 'search' -CallArgs @{ top = 20 } -Label 'sweep, filter-only') 21
    NoteSweep (Call -Id 22 -Tool 'search' -CallArgs @{ top = 20 } -Label 'sweep, immediate repeat (expect cached)') 22
    Start-Sleep -Seconds 12
    NoteSweep (Call -Id 23 -Tool 'search' -CallArgs @{ query = 'zzzznomatch'; top = 20 } -Label 'sweep, term matching nothing') 23

    NoteHealth (Call -Id 30 -Tool 'outlook_health' -CallArgs @{} -Label 'after sweeps') 'after-sweeps'

    NoteHealth (Call -Id 50 -Tool 'outlook_health' -CallArgs @{} -Label 'final') 'final'
}
catch { Add-Content -Path $OutFile -Value "### ERROR: $($_.Exception.Message)" }
finally {
    $err = Stop-McpStdioServer -Session $session -WaitMilliseconds 20000 -KillIfStillRunning
    if ($err) { Add-Content -Path $OutFile -Value "### stderr:`r`n$err" }
    Add-Content -Path $OutFile -Value '### done'
}
