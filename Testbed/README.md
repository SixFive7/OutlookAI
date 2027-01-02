# The test machines: how each is built, and how the tests run on them

Everything a person needs to build the test machines from nothing is in this folder: the steps, the scripts, the settings and
the templates. What a public repository cannot hold is listed in section 6, with where it comes from. Nothing that a machine
needs may exist on that machine alone.

| Machine | What it is | Built in | What runs on it |
| --- | --- | --- | --- |
| `OutlookAI-Build`, and its copies `-Build2` and `-Build3` | Windows and the .NET SDK, no Office, no network | section 1c | the tests that need no Outlook, and every script's self-test: `host/Invoke-TestsOnBuildVm.ps1` |
| `OutlookAI-Indexed`, and its copy `-Indexed3` | Outlook with made-up mailboxes that Windows Search holds, no network | section 1 | the live tests: `host/Invoke-LiveTierOnGuest.ps1`, section 4c |
| `OutlookAI-Unindexed`, and its copy `-Unindexed3` | the same, and Windows Search holds none of it | section 1 | the same |
| `OutlookAI-Exchange` | Outlook with two real Microsoft 365 mailboxes, and the only one with internet | section 1d | the live tests that need Exchange: the same script, section 4e |

**A live test** is one marked `Category=Live`: it drives a real Outlook. None runs on the PC that holds the machines
(section 4d). `Docs/live-tier-on-the-vm.md`, called the runbook here, is the other half of this file: why a machine is as it
is, what was measured on it, and what each guard of a run does.

---

## 0. The install files come first - `MEDIA.md`

Windows, Office and the few other files the machines are built from are not in this repository.
`host/Get-TestbedMedia.ps1` says which are there and right, and with `-Execute` fetches the rest into
`.work\media\`; Windows alone is got by hand. Run it before anything else, not halfway through:
`.work\` is scratch, and may be cleared. Section 6 lists what a new PC needs beside them.

**No clock asks for a rebuild by the calendar.** Windows here never expires. Office is never activated, and
once its 30 days are over Outlook still starts and reads, but creates no item any more. The two Outlook
guests never get that far: their clock stands still inside the 30 days, and the test data does not
age either. The Exchange VM's days do run out, and section 1d has what follows.

And before anything is taken away: **never destroy a working testbed before its replacement runs.**

## 1. The straight list: both Outlook guests, from an empty disk to what a run restores

One list builds both guests. Do it whole for one guest, then for the other. It ends at the checkpoint
`host/Invoke-LiveTierOnGuest.ps1` restores, and at the clone beside each guest. The unindexed guest takes about 1 hour 40
minutes, and the indexed one one to two hours more, for a corpus eight times as large. The unindexed one takes 66 GB of disk,
and 12 GB more for a moment while a checkpoint is taken. What the PC needs before it is section 6; the install files are in
`MEDIA.md`. What was measured on the way, and why a step is as it is, is in the runbook, which section 2.11 there ties
to the checkpoints in use.

| | `OutlookAI-Indexed` | `OutlookAI-Unindexed` |
| --- | --- | --- |
| `$user` in the lines below | `@{ RunLevel = 'Limited' }`, from the first line to the last: only an Outlook that runs NOT elevated feeds the index | `@{}` until step 7b has taken Outlook out of the index, then `@{ RunLevel = 'Limited' }`: an Outlook that runs NOT elevated puts itself in the index within a minute |
| Stores of the tier profile | `tier@vm.invalid` (the hub, the default store), `identity@vm.invalid`, `bystander@vm.invalid`, `Corpus A` | the same without `Corpus A` |
| Corpus (`corpusIdConvention.assigned`) | `vm-indexed`: seed 7777, anchor 2026-10-03, 160,000 items, in `Corpus A`, in both profiles | `vm-unindexed`: seed 7777, anchor 2026-09-16, 20,000 items, in the corpus profile's own `Outlook Data File`, in that profile only |
| Populations (`corpusIdConvention.populations`) | `hub-indexed` 68 items and `bystander-indexed` 342, both with `--all-kinds`; `identity-indexed` 8 | `hub-unindexed` 56, `bystander-unindexed` 300, `identity-unindexed` 8 |
| Windows Search | holds every store | holds none |
| Ends at | `CP-24C-FROZEN-CLOCK` | `CP-18B-FROZEN-CLOCK` |

**How the lines are run.** Host lines, from the repository's top, in PowerShell 7; from a worktree the scripts
that read the credential need `-RepoRoot <the main checkout>`. Guest lines go through PowerShell Direct, in
`C:\OutlookAI-Q5`, which step 4a makes:

```powershell
. Testbed/host/TestbedPool.ps1
$cred = & Testbed/host/Get-GuestCredential.ps1 -VMName <guest>
$s = Open-TestbedSession -VMName <guest> -Credential $cred -Minutes 5 -Say { param($line) Write-Host $line }
Invoke-Command -Session $s {
    Set-ExecutionPolicy -Scope Process Bypass -Force; Set-Location C:\OutlookAI-Q5
    $user = @{ RunLevel = 'Limited' }          # or @{}, by the table above
    $outlook = 'C:\Program Files\Microsoft Office\root\Office16\OUTLOOK.EXE'
}
Invoke-Command -Session $s { <a step's guest lines> }
```

A restart ends the session, so open it again after one. Every guest line ends with `$LASTEXITCODE` 0 unless its
step says otherwise: at any other code stop, and read what the script printed. `Register-InteractiveTask.ps1`
runs its line in the console session, where Outlook can start, elevated unless told `-RunLevel Limited`.

**A restart, at any step, is this line and nothing else.** With the tier profile running, add
`-CancelLogonPrompt`:

    pwsh -File Testbed/host/Restart-Guest.ps1 -VMName <guest> -Execute -Refreeze

It quits Outlook first and refuses when it cannot, restarts without force, and waits until the console session is
back. `shutdown /r` with a time-out above 0 closes Outlook by force with its data files open, which mailbox-safety
rule 7 forbids. `-Refreeze` puts the clock of step 3b back after the boot.

**Hold a lease from before the machine is made until step 9a has frozen it** (section 5b): `host/Set-TestbedLease.ps1
-VMName <guest> -Minutes 240 -Reason 'building <guest>'`, and the same line again before it ends. Without one the idle saver
saves the guest in the middle of a step, and step 9a refuses to freeze it. Step 9a gives it back, because the runs after it
take one of their own.

### The date the guests are built at: 3 October 2026

The guests' clocks stand still just after their test data was built, and a rebuild stands at the same
date, whatever day it is done on. So step 3b sets the clock to 3 October 2026 before Office is there. Then:

- Office's 30 days of grace, which begin at Outlook's first start, begin at that date, and the frozen instant stays
  inside them;
- `Corpus A` and Corpus B come out item for item as they were, so nothing measured on them changes, and nothing
  about them changes in `testbed.json` or in the tests;
- the guest is in summer time, two hours ahead of UTC. The frontier tests need that: a frontier read in local time
  shows only while the hub is younger than the offset less 5 minutes, which is 115 minutes in summer and 55 in
  winter. `T1/FrozenGuestClockTests` and the self-test of `host/Set-GuestClockFrozen.ps1` hold the frozen instants
  to it, before summer time ends on 25 October 2026.

**What a rebuild changes in `testbed.json`** is the guest's record in `frozenClocks`, and only that: `frozenUtc`
and `frozenUnix`, `parentCheckpoint`, and the hub's `anchorUtc`, `shapeKey` and `manifestSha256`, because the hub is
built against the minute it is built in. Step 9a prints or reads all six, and says what becomes of the unindexed guest's
second checkpoint, which stands in the same record. Any other date would need new anchors in
`corpusIdConvention` and `liveTestSettings`, and new numbers in `T1/FrozenGuestClockTests`,
`T1/LiveTestSettingsTemplateTests` and `T1/LiveDataWindowTests`.

**Between step 3b and the last checkpoint, do not save the guest, and restore no checkpoint without running
`guest/Set-GuestClockHold.ps1 -Execute` straight after** (from `CP-02` or older, step 4a's scripts first). Windows
compares its clock with the machine's own about once an hour and corrects a gap of more than a minute. `Set-Date` moves
both, so there is none, until a save or a restore makes one (runbook sections 4.1f and 4.5c).

### The steps

**1 to 3a. Windows** (host; about 12 minutes). The three commands of section 1b. They end at `CP-01-WIN-CLEAN`, with
no disc in it and the answer disc, which holds the password, deleted.

**3b. The clock** (host, then guest):

```powershell
Get-VMIntegrationService -VMName <guest> | Where-Object Id -like '*2497F4DE-E9FA-4204-80E4-4B75C46419C0' | Disable-VMIntegrationService
Invoke-Command -Session $s { Set-Date ([DateTime]::SpecifyKind([DateTime]'2026-10-03T06:00:00', 'Utc').ToLocalTime()) }
```

**4. Office LTSC 2024, and do not start Outlook** (3 to 4 minutes). From its disc image: `MEDIA.md`, "Installing
Office on a guest". Outlook's first start is spent in step 4c. With the drive empty again, checkpoint
`CP-02-OFFICE-INSTALLED`.

**4a. The guest scripts** (host):

```powershell
$files = (Get-ChildItem Testbed/guest -File).FullName + (Resolve-Path McpServer/OutlookAI.Core.AddIn/NativeWindows.cs).Path
Testbed/host/Copy-ToGuest.ps1 -VMName <guest> -Path $files -Destination C:\OutlookAI-Q5
```

All of them, because they need each other, with `McpServer/OutlookAI.Core.AddIn/NativeWindows.cs` beside them, which the
scripts that look at windows compile.

**4b, 4b-ii and 4c. Office's first-run dialogs off, Outlook's own prompts answered, and the tier profile at
Outlook's FIRST start** (guest):

```powershell
.\Register-InteractiveTask.ps1 -Script "& 'C:\OutlookAI-Q5\Set-OfficeFirstRunSuppressed.ps1' -Execute"
.\Register-InteractiveTask.ps1 -Script "& 'C:\OutlookAI-Q5\Set-OfficeFirstRunSuppressed.ps1' -Verify"
.\Register-InteractiveTask.ps1 -Script "& 'C:\OutlookAI-Q5\Set-OutlookProgrammaticAccess.ps1' -Execute"
.\Register-InteractiveTask.ps1 -Script "& 'C:\OutlookAI-Q5\New-TierProfile.ps1' -Execute"
.\Register-InteractiveTask.ps1 @user -Script "Start-Process '$outlook'; Start-Sleep 90"
.\Register-InteractiveTask.ps1 @user -Script "& 'C:\OutlookAI-Q5\Rename-OutlookStore.ps1' -StoreFilePath 'C:\OutlookAI-Tier\Outlook.pst' -DisplayName 'tier@vm.invalid' -Execute"
```

That one start imports the profile, makes `C:\OutlookAI-Tier\Outlook.pst` and binds the account to it. It asks for
the POP3 password on the screen; that stops nothing. Without what `Set-OutlookProgrammaticAccess.ps1` writes, a guest with
no network, whose antivirus is out of date, stops every read of an address or a body on a prompt that nobody answers.

**4d. Restart**, with `-CancelLogonPrompt`.

**4c, the rest, and 4e. The account's password stored, and the corpus profile, which has no account** (guest):

```powershell
.\Register-InteractiveTask.ps1 -Script "& 'C:\OutlookAI-Q5\New-TierProfile.ps1' -StoreSinkPassword -Execute"
.\Register-InteractiveTask.ps1 -Script "& 'C:\OutlookAI-Q5\New-TierProfile.ps1' -Verify"
.\Register-InteractiveTask.ps1 @user -Script "Start-Process '$outlook' -ArgumentList '/PIM','CorpusProfile'; Start-Sleep 90"
.\Register-InteractiveTask.ps1 @user -Script "& 'C:\OutlookAI-Q5\New-OutlookProfile.ps1' -Name CorpusProfile -Verify -WithOutlook"
```

The mail server on the guest takes any password, but an Outlook that holds none asks at every start and never
connects. The corpus profile's own store, `Outlook Data File`, lands in `C:\OutlookAI-Tier` too. `/PIM` makes the
profile, and not a `.prf` file: a profile without an account that came from one stops on "Email Account Setup" at every
start.

**4f. Restart, then the corpus profile the default** (guest). `guest/Build-Corpus.ps1` refuses a default profile with
an account, and the import made the tier profile the default:

```powershell
.\Register-InteractiveTask.ps1 -Script "& 'C:\OutlookAI-Q5\Set-DefaultOutlookProfile.ps1' -Name CorpusProfile -Execute"
```

**5.** Nothing to do. Outlook clears `ImportPRF` itself (section 4b-i).

**5b, 6, 7 and 8b, the host's half: the add-in, the server and tools, the suite, the mail server and the SDK** (host;
3 minutes, and the copying). Start from a checkout without changes: the first line builds its files as they are, the other
two build its HEAD.

```powershell
pwsh -File Testbed/host/Publish-GuestPayload.ps1
pwsh -File Testbed/host/Publish-LiveTierPayload.ps1
pwsh -File Testbed/host/Publish-AddInPayload.ps1
Testbed/host/Copy-ToGuest.ps1 -VMName <guest> -Destination C:\OutlookAI-Q5 -Path .work\testbed-payload\McpServer.zip, .work\testbed-payload\Tools.zip, .work\testbed-livetier-payload\Source.zip, .work\testbed-livetier-payload\NuGet.zip, .work\testbed-addin-payload\AddIn.zip
Testbed/host/Copy-ToGuest.ps1 -VMName <guest> -Destination C:\OutlookAI-Q5\media -Path .work\media\vstor_redist.exe, .work\media\inbucket_3.1.1_windows_amd64.zip, .work\media\dotnet-sdk-11.0.100-win-x64.exe
```

**5b, 6 and 7. The add-in installed, the server and tools unpacked, the mail server** (guest):

```powershell
Expand-Archive .\AddIn.zip -DestinationPath .\addin -Force
.\Register-InteractiveTask.ps1 -Script "& 'C:\OutlookAI-Q5\Install-OutlookAIAddIn.ps1' -Phase Install -Execute"     # exit 2, INSTALLED-NEVER-RAN
Expand-Archive .\McpServer.zip -DestinationPath .\server -Force
Expand-Archive .\Tools.zip -DestinationPath .\tools -Force
.\Install-MailSink.ps1 -ExpectedSha256 <MEDIA.md, "The mail sink"> -Execute
```

**7, the identity account.** Restart, then its store, made as the default store of a profile of its own so that it has
a real Inbox (guest):

```powershell
.\Install-MailSink.ps1 -ExpectedSha256 <the same> -Verify
.\Register-InteractiveTask.ps1 -Script "& 'C:\OutlookAI-Q5\Add-IdentityAccount.ps1' -Phase Mint -Execute"
.\Register-InteractiveTask.ps1 @user -Script "Start-Process '$outlook' -ArgumentList '/PIM','IdentityMint'; Start-Sleep 90"
.\Register-InteractiveTask.ps1 @user -Script "& 'C:\OutlookAI-Q5\Add-IdentityAccount.ps1' -Phase CaptureMint -Execute"
.\Register-InteractiveTask.ps1 @user -Script "& 'C:\OutlookAI-Q5\Rename-OutlookStore.ps1' -StoreFilePath 'C:\OutlookAI-Tier\Outlook Data File - IdentityMint.pst' -DisplayName 'identity@vm.invalid' -Execute"
```

Restart, then the account into the tier profile, which has to be the default for it (guest):

```powershell
.\Register-InteractiveTask.ps1 -Script "& 'C:\OutlookAI-Q5\Set-DefaultOutlookProfile.ps1' -Name OutlookAI-Tier -Execute"
.\Register-InteractiveTask.ps1 -Script "& 'C:\OutlookAI-Q5\Add-IdentityAccount.ps1' -Phase Import -Execute"
.\Register-InteractiveTask.ps1 @user -Script "Start-Process '$outlook'; Start-Sleep 90"
.\Register-InteractiveTask.ps1 @user -Script "& 'C:\OutlookAI-Q5\Add-OutlookPstStore.ps1' -ProfileName OutlookAI-Tier -DisplayName 'identity@vm.invalid' -Path 'C:\OutlookAI-Tier\Outlook Data File - IdentityMint.pst' -Execute"
.\Register-InteractiveTask.ps1 @user -Script "& 'C:\OutlookAI-Q5\Add-IdentityAccount.ps1' -Phase CaptureStore -Execute"
```

Restart with `-CancelLogonPrompt`, then the account bound to its store, its signature, and the stores that no test
writes in (guest; the last line on `OutlookAI-Indexed` only):

```powershell
.\Register-InteractiveTask.ps1 -Script "& 'C:\OutlookAI-Q5\Add-IdentityAccount.ps1' -Phase Bind -Execute"
.\Register-InteractiveTask.ps1 -Script "& 'C:\OutlookAI-Q5\New-TierProfile.ps1' -StoreSinkPassword -Execute"
.\Register-InteractiveTask.ps1 @user -Script "Start-Process '$outlook'; Start-Sleep 90"
.\Register-InteractiveTask.ps1 @user -Script "& 'C:\OutlookAI-Q5\Add-IdentityAccount.ps1' -Phase Verify -TrySmtpAddress"
.\Register-InteractiveTask.ps1 @user -Script "& 'C:\OutlookAI-Q5\Set-OutlookProgrammaticAccess.ps1' -Verify"
.\Register-InteractiveTask.ps1 @user -Script "& 'C:\OutlookAI-Q5\Set-AccountSignature.ps1' -Account 'identity@vm.invalid' -Execute"
.\Register-InteractiveTask.ps1 @user -Script "& 'C:\OutlookAI-Q5\Add-OutlookPstStore.ps1' -ProfileName OutlookAI-Tier -DisplayName 'bystander@vm.invalid' -Path 'C:\OutlookAI-Tier\bystander.pst' -Execute"
.\Register-InteractiveTask.ps1 @user -Script "& 'C:\OutlookAI-Q5\Add-OutlookPstStore.ps1' -ProfileName OutlookAI-Tier -DisplayName 'Corpus A' -Path 'C:\OutlookAI-Tier\corpus-a.pst' -Execute"
```

**7b. The guest's index state, before the corpus exists.** Restart with `-CancelLogonPrompt`, then, Outlook closed
(guest):

```powershell
.\Set-OutlookIndexingDisabled.ps1 -Enable -Execute      # OutlookAI-Indexed
.\Set-OutlookIndexingDisabled.ps1 -Execute              # OutlookAI-Unindexed; from here on $user = @{ RunLevel = 'Limited' }
```

Either line takes ten minutes, for two readings ten minutes apart. On the unindexed guest it may first wait up to
15 minutes for rows that are still in the index. Do not restart in that wait:
Windows then forgets the clean-up, and every row stays. A `NO-INDEXER` within minutes of a boot means that the
search service has not started yet: run it again.

**7c. The add-in's first run, NOT elevated on either guest** (guest). It ends `ADDIN-READY`. Then restart; on the
unindexed guest `.\Set-OutlookIndexingDisabled.ps1 -Verify` has to say `UNINDEXED` after it, ten minutes again, beside
which step 8b can already run:

```powershell
.\Register-InteractiveTask.ps1 -RunLevel Limited -Script "& 'C:\OutlookAI-Q5\Install-OutlookAIAddIn.ps1' -Phase FirstRun -Execute"
```

A checkpoint here, under any name, saves an hour when a later step fails.

**8b. The SDK and the suite, so that the guest can run tests** (guest). It ends `TEST-READY`:

```powershell
Expand-Archive .\Source.zip -DestinationPath .\src -Force
Expand-Archive .\NuGet.zip -DestinationPath .\nuget-offline -Force
.\Install-DotnetSdk.ps1 -ExpectedSha512 <MEDIA.md, "The .NET SDK"> -Execute
.\Register-InteractiveTask.ps1 -Script "& 'C:\OutlookAI-Q5\Set-DefaultOutlookProfile.ps1' -Name CorpusProfile -Execute"
```

**8. Every store into the corpus profile while it is still empty, then the corpus** (guest):

```powershell
.\Register-InteractiveTask.ps1 @user -Script "& 'C:\OutlookAI-Q5\Start-OutlookUnelevated.ps1' -Profile CorpusProfile; Start-Sleep 190"
$stores = [ordered]@{ 'tier@vm.invalid' = 'Outlook.pst'; 'bystander@vm.invalid' = 'bystander.pst'; 'identity@vm.invalid' = 'Outlook Data File - IdentityMint.pst' }
$stores['Corpus A'] = 'corpus-a.pst'      # OutlookAI-Indexed only
foreach ($name in $stores.Keys) {
    .\Register-InteractiveTask.ps1 @user -Script "& 'C:\OutlookAI-Q5\Add-OutlookPstStore.ps1' -ProfileName CorpusProfile -DisplayName '$name' -Path 'C:\OutlookAI-Tier\$($stores[$name])' -Execute"
}
# OutlookAI-Indexed: about 1 h 35 min
.\Register-InteractiveTask.ps1 @user -TimeoutSeconds 28800 -Script "& 'C:\OutlookAI-Q5\Build-Corpus.ps1' -Store 'Corpus A' -CorpusId vm-indexed -Seed 7777 -Anchor 2026-10-03 -Count 160000 -Manifest C:\OutlookAI-Q5\corpus-vm-indexed.jsonl -Execute"
# OutlookAI-Unindexed: about 20 minutes
.\Register-InteractiveTask.ps1 @user -TimeoutSeconds 28800 -Script "& 'C:\OutlookAI-Q5\Build-Corpus.ps1' -Store 'Outlook Data File' -CorpusId vm-unindexed -Seed 7777 -Anchor 2026-09-16 -Count 20000 -Manifest C:\OutlookAI-Q5\corpus-vm-unindexed.jsonl -Execute"
```

**8a. The three populations** (guest; runbook section 3b). `$kinds` is `--all-kinds` on the indexed guest and empty on
the unindexed one, `$g` is `indexed` or `unindexed`:

```powershell
$g = 'indexed'; $kinds = '--all-kinds'
foreach ($p in @(@('hub', 'tier', 8181, $kinds), @('bystander', 'bystander', 8282, $kinds), @('identity', 'identity', 8383, ''))) {
    $now = [DateTime]::UtcNow.ToString('yyyy-MM-ddTHH:mm:ssZ', [Globalization.CultureInfo]::InvariantCulture)
    .\Register-InteractiveTask.ps1 @user -TimeoutSeconds 3600 -Script "& 'C:\OutlookAI-Q5\tools\OutlookAI.RemediationTools.exe' corpus-build --population $($p[0]) --store '$($p[1])@vm.invalid' --allow-store '$($p[1])@vm.invalid' --corpus-id $($p[0])-$g --seed $($p[2]) --anchor $now $($p[3]) --manifest C:\OutlookAI-Q5\corpus-$($p[0])-$g.jsonl --execute"
}
```

**8c. Wait until the index holds it all** (guest, `OutlookAI-Indexed` only, with the Outlook of step 8 still running).
It ends `INDEXED`. It counts the rows of all stores together, and a store that is missing some shows in step 9b:

```powershell
.\Set-OutlookIndexingDisabled.ps1 -Verify -SettleMinutes 1 -WaitMinutes 45 -MinimumOutlookRows 160000
```

**9. The tier profile the default, and the settings file.** Restart, then on the guest:

```powershell
.\Register-InteractiveTask.ps1 -Script "& 'C:\OutlookAI-Q5\Set-DefaultOutlookProfile.ps1' -Name OutlookAI-Tier -Execute"
```

and on the host, which renders the file from the guest's `liveTestSettings` in `testbed.json` and prints the
`Copy-ToGuest.ps1` line for it:

    pwsh -File Testbed/host/New-LiveTestSettings.ps1 -VMName <guest>

**9a. The hub built anew, the clock held, and the frozen checkpoint**, in one go: the frozen instant has to come
within 25 minutes of the hub's anchor, or the frontier tests have no 90 minutes left. On the guest, the hub first:

```powershell
.\Register-InteractiveTask.ps1 -RunLevel Limited -TimeoutSeconds 3600 -Script "& 'C:\OutlookAI-Q5\Reset-HubPopulation.ps1' -Execute"
```

Restart with `-CancelLogonPrompt`, so that Outlook is closed. On the guest, switch off Windows' hourly clock check,
and read what the record needs of the hub: the anchor and the shape key on the first line of its
manifest, and the manifest's hash. `$g` is as in step 8a:

```powershell
.\Set-GuestClockHold.ps1 -Execute
Get-Content .\corpus-hub-$g.jsonl -TotalCount 1; (Get-FileHash .\corpus-hub-$g.jsonl).Hash
```

On the host, an ordinary checkpoint, whose instant is the one that counts. Then the manifests and the logs, while the guest
still runs; then the frozen checkpoint from it, under the name the table above gives; and the lease back:

```powershell
Checkpoint-VM -Name <guest> -SnapshotName CP-04-READY-TO-FREEZE
pwsh -File Testbed/host/Copy-FromGuest.ps1 -VMName <guest>
pwsh -File Testbed/host/Set-GuestClockFrozen.ps1 -VMName <guest> -FromCheckpoint CP-04-READY-TO-FREEZE -NewCheckpoint <CP-24C-FROZEN-CLOCK or CP-18B-FROZEN-CLOCK> -Execute
pwsh -File Testbed/host/Set-TestbedLease.ps1 -VMName <guest> -Release -Reason 'building <guest>'
```

No live run needs the manifests, but only its manifest can take a corpus out of a store again (section 3). Where those of an
earlier build are still on the PC, the script refuses to replace them: give it a folder of their own then, with
`-Destination McpServer\OutlookAI.McpServer.Tests\live-fixtures\vm-corpus\<a new name>`.

`Set-GuestClockFrozen.ps1` turns time synchronisation off in the checkpoint, proves it by restoring it, prints its instant and
leaves the guest saved. Put the six values in the guest's `frozenClocks` record and commit: `T1/FrozenGuestClockTests` proves
from them that every date check holds for 90 minutes after that instant. With the names above nothing else has to change;
another name goes into the runner's `$Guests` table and into `vmPools` as well.

On the unindexed guest, take the entry of `otherCheckpoints` out of that record in the same commit. It is the instant of a
checkpoint of the machine before this one, and beside the new hub it fails that test. Step 9d puts a new one in.

**9b. The first live run**, which is also the proof: `pwsh -File Testbed/host/Invoke-LiveTierOnGuest.ps1 -VMName
<guest>` (section 4c).

**9c. The clone**: `pwsh -File Testbed/host/New-TestbedClone.ps1 -Source <guest> -Name <OutlookAI-Indexed3 or
OutlookAI-Unindexed3> -Execute`. It copies the guest at the checkpoint of its `frozenClocks` record, under the same
name, and sets what a clone needs. Nothing has to be done in it. One live run on it by name is its proof.

**9d. The Office LTSC 2021 state**, `CP-18B-OFFICE2021` on `OutlookAI-Unindexed3`, and its entry in `otherCheckpoints`:
runbook section 4.7a.

### Why the tier profile comes first

With the corpus profile first, `/PIM` on a machine without a profile also makes an empty profile called `Outlook` and makes
that the default, and no script can delete it; the corpus store lands in `Documents\Outlook Files`; and the POP3 account
comes up without a store until the next start. If Outlook has already run on a guest, restart after the import, start Outlook
once more, and run `New-TierProfile.ps1 -Verify` again: it fails, by name, until the account has its store.

### Building a machine under a new name

To practise the build beside the guests in use, or to have the new guest proven before the old one goes. The list
above holds as it is, ids and all, with three things:

- **Its computer name is the one of the guest it copies**: `New-AnswerFile.ps1 -VMName <new name> -ComputerName
  OAI-INDEXED` (or `OAI-UNINDEXED`). The runner checks that name, the opt-in is that name, and Windows allows 15
  characters.
- **The settings file** is rendered with `-VMName` of the guest it copies, and copied in with `-VMName` of the new one.
- **The count of processors in use and the idle saver leave it out** (section 5b), because it is in no pool. While it runs,
  lease the copy of the guest it is built like by hand (`OutlookAI-Indexed3` or `OutlookAI-Unindexed3`), do not start that
  one, and save the new one yourself.

After step 9a its first live run goes from a clone of this repository of its own, from which nothing is pushed. In there:

1. Put the new name in the place of that copy, in `host/TestbedPool.ps1` and in `vmPools` of `testbed.json`. Never in the
   place of the first name of a pool: the settings, the computer name and the frozen clock are looked up under that one.
2. Put step 9a's six values into the `frozenClocks` record of the guest it is built like, and keep the name of the checkpoint.
3. Commit, and run `host/Invoke-LiveTierOnGuest.ps1 -VMName <new name>`, with `-RepoRoot <the main checkout>` for the
   credential.

---

## 1b. Steps 1 to 3 need nobody: the Windows install is unattended

**Three commands and a wait.** Per guest:

    pwsh -File Testbed/host/New-AnswerFile.ps1 -VMName OutlookAI-Indexed
    pwsh -File Testbed/host/New-TestbedVm.ps1  -Name OutlookAI-Indexed `
        -ProjectPath  <the folder that holds one folder per test machine> `
        -IsoPath      .work\media\Win11_25H2_EnglishInternational_x64_v2.iso `
        -AnswerIsoPath .work\testbed-answer\OutlookAI-Indexed\OutlookAI-Indexed-unattend.iso `
        -ProcessorCount 6 -MemoryStartupBytes 12GB -Execute -Start
    pwsh -File Testbed/host/New-TestbedVm.ps1  -Name OutlookAI-Indexed -CompleteInstall -Execute

The first builds a small disc image with `autounattend.xml` and the first-logon script. The second creates a Generation 2
VM with Secure Boot and a virtual TPM, attaches the Windows image and the answer disc as two DVD drives, and boots it. The
third waits for the first logon to finish, seven to ten minutes, ejects both discs, takes `CP-01-WIN-CLEAN` with no disc in
it, and deletes the answer disc. It finishes only a machine that the second made: it reads the record that the second left
in the machine's folder, `<name>.spec.json`, and refuses a machine without one, or with another disc in its drives. Without
`-Execute` the second and the third only say what they would do.

**From a worktree, give the first and the third `-RepoRoot <the main checkout>`**: the credential both need is only there. The
answer disc then lands in that checkout's `.work\testbed-answer\`, and the Windows image is in its `.work\media\`, so give the
second both paths in full.

**What the answer file sets.** The guests match a PC in daily use with Outlook, because that is the machine the live
tests stand for; `MEDIA.md` has the survey of it, "The host configuration the guests match". Both guests get the same, so
that they differ by their mailboxes and the search index alone.

| Setting | Value | Set by |
| --- | --- | --- |
| Edition | Windows 11 Pro, from the multi-edition ISO, no product key | answer file, `/IMAGE/NAME` |
| Disk | GPT: 260 MB EFI, 16 MB MSR, Windows fills the rest, disk 0 wiped | answer file |
| Setup UI and display language | en-GB | answer file |
| System locale (non-Unicode) | en-US | answer file, and again at the first logon |
| User locale / formats | nl-NL - so `25-8-2026` and `4.000,50` | answer file, and again at the first logon |
| Time zone | `W. Europe Standard Time` - the build VM is set to UTC afterwards (section 1c) | answer file |
| Keyboard | `00020409`, United States-International, on every language | answer file, forced at the first logon |
| Preferred languages | **en-NL then nl-NL** | first-logon script only - see below |
| Home location | Netherlands, GeoId 176 | first-logon script |
| Account | one local administrator, from the gitignored credential; its password never expires | answer file; the password's term in the first-logon script |
| Autologon | on, 999 logons | answer file |
| Sleep, hibernate, fast startup, screen saver | all off | first-logon script |
| Windows' weekly defragmentation | off: the machine's file on the host grows by every block it moves, 10 GB in two and a half minutes | first-logon script |

**The one thing an answer file cannot say.** `en-NL` (English, Netherlands) is a *transient* language: Windows gives it a
number out of the `0x2000` block while it runs, so there is none to write down and no way to name it in XML.
`guest/Complete-FirstLogon.ps1` therefore sets the language list with `Set-WinUserLanguageList` once the account exists, and
gives each entry the keyboard `00020409` under the number Windows chose.

**Read `C:\Windows\Setup\first-logon.log` on the guest before trusting it.** The script logs each step, and at its end it
reads back the languages, formats, location, time zone, the password's term, the defragmentation and the Windows version;
compare that with the table in `MEDIA.md`. For sleep and the screen saver there are the lines of their steps alone. It runs
only where the account is `vmadmin` and the computer name begins with `OAI-`, and looks at that before it opens its log. So
on a guest without that log Setup has not reached the first logon yet, or the script refused: run it there by hand to read
why. `New-AnswerFile.ps1` makes the computer name from the VM's, `OAI-INDEXED` from
`OutlookAI-Indexed`, and refuses one without `OAI-` in front; `-ComputerName` gives another, of 15 characters at most.

**No Windows 11 requirement is bypassed.** There is no `LabConfig`, `BypassTPMCheck`, `BypassSecureBootCheck` or
`BypassRAMCheck` anywhere. A Generation 2 VM with a virtual TPM and Secure Boot meets the requirements, and a guest without
those checks is not the machine people use.

**What `New-AnswerFile.ps1` needs**: the credential file of section 4, and something to build a disc image with. It takes
`oscdimg.exe` from the Windows ADK's Deployment Tools when that is there, and otherwise the IMAPI2FS COM object that comes with
Windows. When neither works it says what is missing, takes the filled-in answer file away again and leaves a disc that was
already there as it was, because a broken answer disc looks exactly like an ordinary Windows setup that asks questions.

**Rebuilding after a change.** Edit `guest/autounattend.template.xml` or `guest/Complete-FirstLogon.ps1`, run
`host/New-AnswerFile.ps1` again and create the VM again. It refuses to replace a disc image that is still there, because one
that survives belongs to an unfinished build, or to a guest with a checkpoint that was taken while the disc was in it; such a
checkpoint cannot be restored without the file. Pass `-Replace` once nothing needs it, or build elsewhere with `-OutDir`.

**The password stays out of this repository.** The committed template has placeholders where it goes. The generator fills them
in and writes only under `.work/`; it refuses any other path inside the repository.
`Tools/Checks/check-testbed-references.ps1` check 7 fails when the template stops holding placeholders, or when a filled
`autounattend.xml` is tracked. **The answer disc holds the password in clear text**, so let step 3a delete it: after both discs
are out and `CP-01-WIN-CLEAN` is taken. Not by hand and not before.

**One keystroke this cannot avoid.** Microsoft's image boots through a loader that asks "Press any key to boot from CD or DVD"
and gives up after a few seconds, and no VM setting removes that. `-Start` types at the guest's own keyboard over WMI
(`Msvm_Keyboard`) for the first 20 seconds, without a window. Where that does not work, press a key in the console once;
everything after it needs nobody.

---

## 1c. The build VM: `OutlookAI-Build`, where the tests without Outlook run

The suite without the live tests, and every script's `-SelfTest`, run on this machine, through
`host/Invoke-TestsOnBuildVm.ps1`. One of them also runs on the PC itself, that of `Tools/Checks/measurement-gate.ps1`: the
guard `check-measurement-privacy.ps1` has it as one of its checks. It holds Windows, the .NET SDK and the NuGet packages of
a commit: no Office, no mailbox and no network. Its computer name is `OAI-BUILD`, and its record is `testbed.json`'s
`buildVm`. How it is built from nothing is at the end of this section.

**Using it**, from any checkout or worktree, in Windows PowerShell 5.1 or PowerShell 7:

    pwsh -File Testbed/host/Invoke-TestsOnBuildVm.ps1                  # this checkout's HEAD: the suite and every self-test
    pwsh -File Testbed/host/Invoke-TestsOnBuildVm.ps1 origin/master    # any commit, branch or tag
    pwsh -File Testbed/host/Invoke-TestsOnBuildVm.ps1 -Filter 'FullyQualifiedName~T1.SweepSortWiringTests' -SkipSelfTests
    pwsh -File Testbed/host/Invoke-TestsOnBuildVm.ps1 -SkipSuite -SelfTestInclude 'Testbed/host/*'

It tests a COMMIT. What is not committed is left out, and the run says how many changes that were: commit first, a
work-in-progress commit is fine. A full run takes about 16 minutes once it has a machine, and first it waits for one, so call
it in the background.

| Exit code | What it says |
| --- | --- |
| 0 | everything passed |
| 1 | a test failed or was skipped, in the suite or in the second time zone; a self-test failed; a suite hung; or the filter, or a pattern of `-SelfTestInclude`, selected nothing |
| 2 | the commit does not restore or does not build |
| 3 | nothing was tested: the VM, the lock or a time limit. A run whose results came back is judged by them, whatever went wrong on this side |
| 4 | refused |

**What comes back** is in `.work\build-vm-runs\<run>\` of the checkout it ran from: `summary.txt`, `summary.json`,
`vm\trx\suite.trx`, for the whole suite also `vm\trx\t3\suite-t3.trx`, the other half of it, which runs beside the first,
`vm\trx\zone.trx`, `vm\run.log`, and the log of every build, test and self-test.

**The machine's time zone is UTC**, other than the PC's and the Outlook guests', so that the tests meet two zones. A failure
here that W. Europe would not show is a time-zone bug until shown otherwise: fix it with a T1 test that holds it in both
zones, and leave the VM's zone as it is. The zone is in the base checkpoint (B3 and B4 below), and the runner refuses a guest
that reads another than `testbed.json`'s `buildVm.timeZone`.

**The tests that can read the machine's zone run a second time, in W. Europe Standard Time.** In UTC the machine's zone and
UTC are one, so a test that compares a local time with a UTC one proves nothing there. Such a test carries
`[Trait("TimeZone", "Machine")]`. After the suite the guest script switches the VM's zone, asks a new process which zone it
sees, runs `Category!=Live&TimeZone=Machine`, and switches back; every run does it except one with `-SkipSuite`. The `zone
pass` line of `summary.txt` has its counts, and a test that fails only there stands under `FAILED IN THE ZONE PASS`.
`T1/TimeZoneMarkerTests` walks the compiled code from every test and fails one that can read the machine's zone and carries
no mark. `AGENTS.md` has the rule for writing such a test.

**Every run starts from the same machine.** The runner restores `CP-04-SDK11-TEST-READY-UTC` before the run and again after
it, and the VM rests saved. So no run finds anything of an earlier one, no NuGet cache, no registry value, no program that
did not end, and a VM at rest takes no memory. Every run also starts a hidden helper that restores and saves the VM when the
run itself is stopped half-way.

**The build pool.** `OutlookAI-Build2` and `OutlookAI-Build3` are copies of the first machine, made by
`host/New-TestbedClone.ps1` from that checkpoint: the same computer name, account, SDK and packages, so each gives a commit
the same run. `host/TestbedPool.ps1` lists them, a run takes whichever is free, one run per VM, and `-VMName` holds it to one.
A copy takes about 27.5 GB of disk, and 6 GB of memory while it runs. **After the base checkpoint is replaced the copies are
made again**: remove each with `Remove-VM` and then its own folder, beside the source's, run `host/New-TestbedClone.ps1 -Source
OutlookAI-Build -Name OutlookAI-Build2,OutlookAI-Build3 -Execute`, prove each with a run that names it, and record them in
`testbed.json`'s `vmPools`. The runner's `-SelfTest` fails while that record and the list do not agree, or while a copy rests on
a checkpoint its source no longer has.

**Waiting.** Runs wait in a line of ticket files, `%SystemDrive%\OutlookAI-Testbed\queue\`, first come first served, and ask
Hyper-V nothing while they wait: a free VM shows in its lock and its lease. A run also waits, and holds nothing, while the gate
of section 5b is shut. The runner keeps its own state in `%SystemDrive%\OutlookAI-Testbed\build-vm\`: the lock and its owner,
`runner.lock` and `runner.owner.json` for `OutlookAI-Build` and `runner.<vm>.lock` and `runner.<vm>.owner.json` for a copy;
`runs.log`, with a start and an end line per run; and `janitor.log`.

**What a run leaves on this PC, with either runner** (`host/RunCopies.ps1` has the rules). A run that passed removes its
copies of what the commit can make again, and the `disk` line of its summary says how much that freed. A run that failed or
was not tested keeps everything. The next run of either runner, in any checkout of the repository, clears the copies of every
run that ended 60 minutes ago or more; a run that still goes is known by `run.lock`, which it holds open. A build tree goes
only when it holds nothing but the commit and what a build made in it. Logs, results, summaries, screenshots and crash dumps are never
cleared. `host/Clear-RunCopies.ps1` does the same by hand.

### The build VM from nothing

In PowerShell 7, at the top of a checkout of this repository, as a user who may manage Hyper-V; about forty minutes with
the proof, once the install files are there. Section 6 lists what the PC has to have, and section 4 the guest password's file, the one thing made by hand
here. **Beside a build VM that still works, take another name** (`MEDIA.md`, "The rule") and add it to the build pool:
`$TestbedPools` in `host/TestbedPool.ps1` and `testbed.json`'s `vmPools`, which the runner's `-SelfTest` compares. The
computer name stays `OAI-BUILD` whatever the VM is called: the scripts on the machine look for it.

```powershell
$vm = 'OutlookAI-Build'
$machines = '<the folder that holds one folder per test machine>'
. Testbed/host/TestbedPool.ps1
. Testbed/host/TestbedMedia.ps1
function Invoke-OnGuest([string] $Text) {
    $s = Open-TestbedSession -VMName $vm -Credential (Testbed/host/Get-GuestCredential.ps1 -VMName $vm)
    try { Invoke-Command -Session $s -ArgumentList $Text { param($t) Set-ExecutionPolicy -Scope Process Bypass -Force; & ([scriptblock]::Create($t)) } }
    finally { Remove-PSSession $s }
}
Testbed/host/Set-TestbedLease.ps1 -VMName $vm -Minutes 180 -Reason 'building the build VM'
```

**B1. The install files**: Windows and the .NET SDK. The Windows image is got by hand (`MEDIA.md`, "Windows").

```powershell
Testbed/host/Get-TestbedMedia.ps1 -Id windows, dotnet-sdk -Execute
```

**B2. Windows**, unattended, with no network: the adapter stays disconnected for good. The memory is fixed at 6 GB, because
every run restores a saved state as large as it. Windows is in after about ten minutes; the last line waits for it, takes
`CP-01-WIN-CLEAN` without a disc in the drives and deletes the answer disc, which holds the password.

```powershell
Testbed/host/New-AnswerFile.ps1 -VMName $vm -ComputerName OAI-BUILD
Testbed/host/New-TestbedVm.ps1 -Name $vm -ProjectPath $machines -IsoPath .work\media\Win11_25H2_EnglishInternational_x64_v2.iso -AnswerIsoPath ".work\testbed-answer\$vm\$vm-unattend.iso" -ProcessorCount 4 -MemoryStartupBytes 6GB -StaticMemory -Execute -Start
Testbed/host/New-TestbedVm.ps1 -Name $vm -CompleteInstall -Execute
```

**B3. The SDK, the packages and UTC.** The payload is this commit's source and every NuGet package it needs. The install
builds that source without a network and runs one class of tests, and ends in `TEST-READY`. About nine minutes.

```powershell
Testbed/host/Publish-LiveTierPayload.ps1
$sdk = Get-TestbedMediaItem dotnet-sdk
Testbed/host/Copy-ToGuest.ps1 -VMName $vm -Path ".work\media\$($sdk.file)" -Destination "C:\OutlookAI-Q5\media\$($sdk.file)"
Testbed/host/Copy-ToGuest.ps1 -VMName $vm -Path .work\testbed-livetier-payload\Source.zip, .work\testbed-livetier-payload\NuGet.zip, Testbed\guest\Install-DotnetSdk.ps1 -Destination C:\OutlookAI-Q5
Invoke-OnGuest "
    Expand-Archive C:\OutlookAI-Q5\Source.zip -DestinationPath C:\OutlookAI-Q5\src -Force
    Expand-Archive C:\OutlookAI-Q5\NuGet.zip -DestinationPath C:\OutlookAI-Q5\nuget-offline -Force
    & C:\OutlookAI-Q5\Install-DotnetSdk.ps1 -ExpectedSha512 $($sdk.sha512) -Execute
    Set-TimeZone -Id UTC"
```

**B4. The base every run restores.** The restart ends every program that still has the old time zone. The checkpoint is taken
while the VM runs, so a run wakes it in seconds where a start would take a minute; it waits for a minute without work.

```powershell
Testbed/host/Restart-Guest.ps1 -VMName $vm -Execute
Invoke-OnGuest '(Get-TimeZone).Id; & C:\OutlookAI-Q5\Install-DotnetSdk.ps1 -Verify'      # UTC, TEST-READY
$quiet = 0; while ($quiet -lt 6) { Start-Sleep 10; if ((Get-VM $vm).CPUUsage -le 1) { $quiet++ } else { $quiet = 0 } }
Checkpoint-VM -Name $vm -SnapshotName CP-04-SDK11-TEST-READY-UTC
Save-VM -Name $vm
Testbed/host/Set-TestbedLease.ps1 -VMName $vm -Release -Reason 'building the build VM'
```

**B5. The proof**: a commit whose result is known, the whole suite and every self-test. The machine takes 44 GB on the disk
after it.

```powershell
pwsh -File Testbed/host/Invoke-TestsOnBuildVm.ps1 -VMName $vm
```

**The clones** come last: `host/New-TestbedClone.ps1 -Source OutlookAI-Build -Name OutlookAI-Build2,OutlookAI-Build3 -Execute`.

**When the packages move**, nothing has to be done: a run brings what the VM's packages lack
(`host/PackageFeedStore.ps1`), which costs it a few seconds. To spare those, do B3 and B4 again from
`CP-04-SDK11-TEST-READY-UTC` at a newer commit, and replace that checkpoint under its own name, on every member of the pool or
by making the clones again. **A next .NET SDK** goes in the same way, with its entry in `media/media.json` changed first; the
runbook's section 4.12 has how one goes in beside another.

**Office, if a test ever needs it** (none does): from its disc image (`MEDIA.md`, "Installing Office on a guest") and
`guest/Set-OfficeFirstRunSuppressed.ps1 -Execute` on top of `CP-04-SDK11-TEST-READY-UTC`, then a checkpoint
`CP-05-OFFICE-INSTALLED`, and in one commit the runner's `$BaseCheckpointName` and `testbed.json`'s
`buildVm.runnerBaseCheckpoint` and `checkpoints`. Nobody has done it.

---

## 1d. The fourth machine: `OutlookAI-Exchange`, where the Exchange-only tests run

**Two Microsoft 365 mailboxes and nothing else**, both in Outlook's cached mode in one profile, both indexed by
Windows Search: a real mailbox with real mail, which every test only reads, and a test account, the one mailbox the tests
write in (§4e). No PST, no mail sink, no generated population. It runs the live tests that need an Exchange profile -
`Requires=CachedExchange`, with every other test whose capabilities it has; `Requires=DelegateStore` in a second Outlook
profile, where the test account's mailbox is somebody else's (§4e). Neither address is written in this repository:
`testbed.json` names each mailbox by its role and the scripts read the address at run time from its credential file.

**The one test machine with internet** - Hyper-V's Default Switch NAT - because its mailboxes live at Microsoft;
`AGENTS.md`, "Dependencies", allows it for this machine alone. It is connected only after Windows and Office are in, so
both are the other guests' offline install.

Its record is `testbed.json`'s `exchangeVm` block and `liveTestSettings.OutlookAI-Exchange` section, and how it is used and
kept is in the runbook's §4.4, §4.4a and §4.23. **What follows is the way to build one from an empty disk**, and to build it
again when Office's licence runs out (runbook §4.4a, "When Office's licence runs out").

### What this repository cannot hold

| What | Where it lives | How to get it again |
| --- | --- | --- |
| Windows, Office, the .NET SDK, the VSTO runtime | `.work\media\`, gitignored | `MEDIA.md`: address, version, size and hash of each |
| The guest account's name and password | `live-fixtures\vm-credentials.json`, gitignored | choose them (§4) |
| The real mailbox | the maintainer's Microsoft 365 tenant, and `live-fixtures\exchange-credentials.json`, gitignored: its address, its password and the secret of its authenticator | any Exchange Online mailbox will do: no test needs a certain mail in it, and none writes in it |
| The test account | the same tenant, and `live-fixtures\exchange-credentials-ai-test.json`, gitignored: the same three | a user of the tenant whose licence includes an Exchange Online mailbox. **No mail has to be put in it**: every test makes its own and takes it away again, and the run for a shared mailbox puts its eight mails there itself (runbook §4.21). Only the run `-EarlierPolicy` (runbook §4.24) needs an account that is in use: it fails unless the Inbox, Sent Items or Deleted Items hold mail of more than three days ago. On a new account, leave that run until somebody has used it for that long |
| The real mailbox's Full Access to the test account's | the tenant | an Exchange administrator, once, in Exchange Online PowerShell: `Add-MailboxPermission -Identity <test account> -User <real mailbox> -AccessRights FullAccess`. Its `-AutoMapping` is on by default, and that is what puts the test account's mailbox in the profile a second time (item 6 below). The `Requires=DelegateStore` runs need it, and so do the tests of a mailbox that is listed twice |
| The names of the runs that may have left a test mail | `C:\OutlookAI-Testbed\exchange-runs\ledger.jsonl` on the host | it starts anew by itself. What that means is under "A new host" below |

`live-fixtures\` is `McpServer/OutlookAI.McpServer.Tests/live-fixtures/` of the checkout the scripts run from, or of the
one `-RepoRoot` names; the files in it are never copied. **Only the maintainer can bring the two sign-ins.** Their files are readable by one Windows
user on one PC (DPAPI, `ConvertFrom-SecureString`), so on another PC, or after Windows is installed again, they are
made anew, by the person who holds the secrets, in a PowerShell window at the top of the checkout:

```powershell
$file = 'exchange-credentials.json'        # and once more with 'exchange-credentials-ai-test.json'
[ordered]@{
    account       = Read-Host 'The address'
    passwordDpapi = Read-Host 'The password' -AsSecureString | ConvertFrom-SecureString
    totpUriDpapi  = Read-Host 'The authenticator, as otpauth://totp/...' -AsSecureString | ConvertFrom-SecureString
    protection    = 'DPAPI, this Windows user on this PC'; storedUtc = [DateTime]::UtcNow.ToString('o')
} | ConvertTo-Json | Set-Content "McpServer\OutlookAI.McpServer.Tests\live-fixtures\$file"
Testbed/host/Get-ExchangeCredential.ps1 -Account (Testbed/host/Get-ExchangeCredential.ps1 -AddressOf $file) -TotpCode
```

The last line makes a code of it, which must be the one the authenticator app shows. Microsoft shows the secret once,
when an authenticator is added at `https://mysignins.microsoft.com/security-info` ("I want to use a different
authenticator app", then "Can't scan image?"), so a lost one is replaced by adding another authenticator. It goes in as
`otpauth://totp/<any name>?secret=<the secret>`. For an account without a second factor leave the `totpUriDpapi` line
and the last one out.

### The build

In PowerShell 7, at the top of the checkout, as a user who may manage Hyper-V, the lines of each step in one go. The lease
(§5b) keeps other runs away, and keeps the idle-saver from saving the machine under your hands. A guest line that prints
`exit` and another number than 0 has failed: stop there, unless the step names the word it ends in.

```powershell
$vm = 'OutlookAI-Exchange'
$machines = 'E:\Hyper-V\OutlookAI'          # the folder that holds one folder per test machine
$signIns = (Get-Location).Path              # the checkout whose live-fixtures folder holds the sign-in files
. Testbed/host/TestbedPool.ps1
$cred = Testbed/host/Get-GuestCredential.ps1 -VMName $vm -RepoRoot $signIns
function Invoke-OnGuest([string] $Text) {
    $s = Open-TestbedSession -VMName $vm -Credential $cred
    try { Invoke-Command -Session $s -ArgumentList $Text { param($t) Set-ExecutionPolicy -Scope Process Bypass -Force; & ([scriptblock]::Create($t)); if ($LASTEXITCODE) { "exit $LASTEXITCODE" } } }
    finally { Remove-PSSession $s }
}
function Invoke-OnGuestDesktop([string] $Text, [string] $RunLevel = 'Limited') {
    Invoke-OnGuest "& 'C:\OutlookAI-Q5\Register-InteractiveTask.ps1' -RunLevel $RunLevel -Script '$($Text.Replace("'", "''"))'"
}
Testbed/host/Set-TestbedLease.ps1 -VMName $vm -Minutes 480 -Reason 'building the Exchange machine'
```

**E1. Windows**, unattended and offline, its first checkpoint, and the answer disc with the password in it deleted. The
guest account's password never expires.

```powershell
Testbed/host/New-AnswerFile.ps1 -VMName $vm -RepoRoot $signIns -ComputerName OAI-EXCHANGE
Testbed/host/New-TestbedVm.ps1 -Name $vm -ProjectPath $machines -IsoPath .work\media\Win11_25H2_EnglishInternational_x64_v2.iso -AnswerIsoPath "$signIns\.work\testbed-answer\$vm\$vm-unattend.iso" -ProcessorCount 4 -MemoryStartupBytes 8GB -StaticMemory -Execute -Start
Testbed/host/New-TestbedVm.ps1 -Name $vm -CompleteInstall -RepoRoot $signIns -Execute      # waits for Windows, then CP-01-WIN-CLEAN
```

**E2. Office**, offline, from the other guests' disc image (`MEDIA.md`, "Installing Office on a guest"):
16.0.17932.20884, no product key, updates off. Its 30 days begin with Outlook's first start, in E4, and not here: the
machine can wait at this checkpoint.

```powershell
$guestFiles = (Get-ChildItem Testbed/guest -File).FullName + 'McpServer/OutlookAI.Core.AddIn/NativeWindows.cs'
Testbed/host/Copy-ToGuest.ps1 -VMName $vm -RepoRoot $signIns -Path $guestFiles -Destination C:\OutlookAI-Q5
Set-VMDvdDrive -VMDvdDrive @(Get-VMDvdDrive -VMName $vm)[0] -Path (Resolve-Path .work\media\office-ltsc2024-16.0.17932.20884.iso).Path
Invoke-OnGuest 'D:\setup.exe /configure D:\office-ltsc2024.xml | Out-Null; "setup.exe ended with $LASTEXITCODE"'
Invoke-OnGuestDesktop "& 'C:\OutlookAI-Q5\Set-OfficeFirstRunSuppressed.ps1' -Execute; & 'C:\OutlookAI-Q5\Set-OfficeFirstRunSuppressed.ps1' -Verify" Highest     # it writes policy keys
foreach ($d in Get-VMDvdDrive -VMName $vm) { Set-VMDvdDrive -VMDvdDrive $d -Path $null }
while (@(Get-VMDvdDrive -VMName $vm | Where-Object Path).Count -gt 0) { Start-Sleep -Seconds 1 }
Checkpoint-VM -Name $vm -SnapshotName CP-02C-OFFICE-INSTALLED
```

**E3. The internet**, with Windows' own updates paused and the Microsoft Store's switched off before the cable is in:
otherwise Windows' own begin within seconds and restart it when they like, and the Store's begin as Outlook first starts
(runbook §4.23). E6 installs Windows' own.

```powershell
Invoke-OnGuest "& 'C:\OutlookAI-Q5\Set-WindowsUpdates.ps1' -Pause"
Connect-VMNetworkAdapter -VMName $vm -SwitchName 'Default Switch'
Testbed/host/Invoke-ExchangeSignIn.ps1 -VMName $vm -RepoRoot $signIns -Mode Preflight -DefenderOnly      # signatures of today, or Outlook asks before it lets a program in
```

**E4. Both accounts, and the index.** Outlook's first start makes the profile `Outlook` with the real mailbox, and its
own "Add Account" adds the test account. The passwords are typed from the host (below), the offer to register the device
is declined, and Outlook wants a restart after the second account. Before it starts again, `Set-OutlookStoreOrder.ps1`
puts each account's own mailbox before the copy of the test mailbox that Exchange adds (item 6 below).

- When the first line stops at "step 1" with `NOT-FOUND`, Outlook's window was not there in time and nothing was typed:
  run it again without `-StartOutlook`.
- When the start of Outlook says `FAILED: OUTLOOK.EXE is not running`, Outlook crashed. That happened once, in a start
  without the right order. Start it again: it then asks whether to start in safe mode, and waits. In a second window with
  the setup above,
  `Invoke-OnGuestDesktop "& 'C:\OutlookAI-Q5\Connect-ExchangeAccount.ps1' -Step Choose -ControlName No"` answers that.

```powershell
Testbed/host/Invoke-ExchangeSignIn.ps1 -VMName $vm -RepoRoot $signIns -Mode NewProfile -StartOutlook
Testbed/host/Invoke-ExchangeSignIn.ps1 -VMName $vm -RepoRoot $signIns -Mode AddAccount -Account hub
Testbed/host/Restart-Guest.ps1 -VMName $vm -RepoRoot $signIns -Execute
Invoke-OnGuest "& 'C:\OutlookAI-Q5\Set-OutlookStoreOrder.ps1' -Execute"                                          # STORE-ORDER-RIGHT
Invoke-OnGuest "& 'C:\OutlookAI-Q5\Start-OutlookUnelevated.ps1' -Profile Outlook -MinUptimeSeconds 240"
Testbed/host/Invoke-ExchangeSignIn.ps1 -VMName $vm -RepoRoot $signIns -Mode Preflight                    # both SIGNED-IN
Invoke-OnGuestDesktop "& 'C:\OutlookAI-Q5\Set-OutlookIndexingDisabled.ps1' -Verify -SettleMinutes 1 -WaitMinutes 10 -MinimumOutlookRows 1"   # INDEXED
Checkpoint-VM -Name $vm -SnapshotName CP-03B-EXCHANGE-SIGNED-IN
```

**E5. The add-in and the SDK's installer.** The add-in comes after both accounts, never before: it has Outlook keep all
mail for every account added later (`SyncWindowSetting` 0), while the runner expects the test account on Outlook's own
one year and refuses anything else as what a killed run left.

```powershell
Testbed/host/Publish-AddInPayload.ps1 -VstoRuntimePath .work\media\vstor_redist.exe
Testbed/host/Restart-Guest.ps1 -VMName $vm -RepoRoot $signIns -Execute                                   # Outlook closed
Testbed/host/Copy-ToGuest.ps1 -VMName $vm -RepoRoot $signIns -Path .work\testbed-addin-payload\AddIn.zip -Destination C:\OutlookAI-Q5\AddIn.zip
Testbed/host/Copy-ToGuest.ps1 -VMName $vm -RepoRoot $signIns -Path .work\media\vstor_redist.exe, .work\media\dotnet-sdk-11.0.100-win-x64.exe -Destination C:\OutlookAI-Q5\media
Invoke-OnGuest 'Expand-Archive C:\OutlookAI-Q5\AddIn.zip -DestinationPath C:\OutlookAI-Q5\addin -Force'
Invoke-OnGuestDesktop "& 'C:\OutlookAI-Q5\Install-OutlookAIAddIn.ps1' -Phase Install -Execute" Highest     # INSTALLED-NEVER-RAN
Invoke-OnGuestDesktop "& 'C:\OutlookAI-Q5\Install-OutlookAIAddIn.ps1' -Phase FirstRun -Execute"            # ADDIN-READY
Checkpoint-VM -Name $vm -SnapshotName CP-08B-ADDIN-READY
```

**E6. Windows' updates, the suite, and the checkpoint the runner restores.** One run does the rest: it stages the commit,
installs the SDK, updates Windows to the end and holds it at the version it has (25H2), pauses the updates again, has both
mailboxes come down anew, reads Office's licence and runs the tests that write nothing. When they are green it takes the
checkpoint and rests on it. Exit 0 says that it did. Exit 3 says that there is no `CP-12B-WINDOWS-UPDATED`, and the first
line of `summary.txt` says why: the drive has under 60 GB free, for one. Repair that and give the same command again. It
takes the lease itself, so give yours back first.

```powershell
Testbed/host/Set-TestbedLease.ps1 -VMName $vm -Release -Reason 'building the Exchange machine'
pwsh -File Testbed/host/Invoke-LiveTierOnGuest.ps1 -VMName OutlookAI-Exchange -RepoRoot $signIns -Checkpoint CP-08B-ADDIN-READY -RestingCheckpoint CP-08B-ADDIN-READY -UpdateWindows -GreenCheckpoint CP-12B-WINDOWS-UPDATED -RestOnGreen -FilterSuffix '&Writes=Nothing'
```

**E7. The proof that it writes too**: `pwsh -File Testbed/host/Invoke-LiveTierOnGuest.ps1 -VMName OutlookAI-Exchange -RepoRoot $signIns`, §4e's
whole run, or a few of its tests with `-FilterSuffix '&FullyQualifiedName~LiveDraftTests'`.

**The names.** The checkpoints have the names of `testbed.json`'s list, so on a new host nothing in the repository
changes. **To build the machine again inside itself**, restore `CP-02C-OFFICE-INSTALLED`, copy the guest scripts once more
(the first two lines of E2) and go on at E3. Each checkpoint then needs a name of its own, the next letter behind the
number, and the last one's name goes into `testbed.json` (`exchangeVm.checkpoints`, as the last), into
`Invoke-LiveTierOnGuest.ps1` (the machine's `Checkpoint`, and its self-test) and into the runbook's §2.11.

**What the steps took for the machine in use.** E5, E6 and E7 ran as they stand here, from a fresh clone. E2 to E4 ran line
by line, with repairs to this list between them. E1 was not run for it: its Windows is an older unattended install, in which
two things that E1 does were done by hand, the password that never expires and the weekly defragmentation that is off.

| Step | How long | What its checkpoint takes on the disk, with the machine's memory in it |
| --- | --- | --- |
| E2 | 4 minutes | 20 GB, on the 22 GB of E1 |
| E3 | 3 minutes | none |
| E4 | 14 minutes, its lines added up | 12 GB, taken with the machine off |
| E5 | 4 minutes | 6 GB |
| E6 | 66 minutes, 42 of them Windows' updates | 25 GB, and up to 31 GB while it runs |
| E7 | 74 minutes, 67 of them tests | none |


**What the build changes, and where.** On the machine: all of the above, and a checkpoint takes it back. In the two
mailboxes: no mail, contact or appointment; Outlook makes the folders and settings of its own that it makes in every
mailbox it opens. In the tenant: two sign-ins in its log, and no device. The runs of E6 and E7 write in the test account
alone, and take back what they wrote.

**The mailboxes on the PC.** A run needs both accounts connected, and each mailbox in the index once, with rows; the
runner sets the test account to keep all its mail and waits for the rest. Both mailboxes are small, and a run that starts
from a checkpoint has their copies made anew: both stand in the index at the first look, seconds after Outlook has started.

**A new host** has no list of earlier runs. Nothing can go wrong by that: a run takes away only what a run on the list
made, so when the test account holds a test mail of a run that is not on it, the run refuses before it starts, with
`TAGGED ITEM OF NO RECORDED RUN IN THE HUB`, and deletes nothing. The mail's own subject names its run, behind
`[OutlookAI-McpTest]`: `oair` and fourteen digits. Put that name on the list and the next run takes the mail away:
`Add-Content C:\OutlookAI-Testbed\exchange-runs\ledger.jsonl '{"marker":"oair<the digits>","event":"started"}'`.

### The sign-in, and what the machine taught

**Where the secrets go.** Each account's credential is its own gitignored file in `live-fixtures/` (§4), read only by
`host/Get-ExchangeCredential.ps1 -Account <address>`, in memory, on the host, at the moment each secret is typed.
`host/Invoke-ExchangeSignIn.ps1` types a password only for an account that `testbed.json`'s `exchangeVm.accounts` records,
given by role (`-Account hub`, `-Account bystander`) or address. After the password it READS the next page before it types
anything (`guest/Connect-ExchangeAccount.ps1 -Step Page`): a code page is answered only for an account with a TOTP secret,
and any other second-factor page - "More information required" (MFA registration), "Approve sign in request", "Verify your
identity" - stops the sign-in with exit 5 and the page's own words, for the maintainer. Nothing is clicked on his behalf,
"Skip for now" included.

The guest never receives a secret as data: the host types it through Hyper-V's synthetic keyboard
(`Msvm_Keyboard.TypeText`), so no script, task definition, job directory or pipe in the guest ever holds it, and the guest's
one copy is the token cache Windows keeps for Outlook. Keystrokes go wherever the focus is, so the guest half finds the page,
puts the focus on the one field, reads it back - a password field for the password - and HOLDS it while the host types.
Anything else - `LOST-FOCUS`, `NOT-FOUND`, a timeout - stops the run with nothing typed. It answers the device-registration
offer with "No, this app only", never "Yes", which would add a device to the tenant.

**A checkpoint undoes nothing on the server.** Every change to a mailbox is permanent at Microsoft: restoring a checkpoint
only makes the cached copy sync again. **A restore outside the runner must also set both .ost files aside**
(`guest/Reset-OutlookOfflineStore.ps1 -Execute -ResetSearchIndex`, once `host/Restart-Guest.ps1` has quit Outlook), or go
through the runner's `-Checkpoint`, which does it: a restored .ost is older than the server, and Outlook refuses it.

**An account that stays disconnected** has no network, an old .ost or a lapsed sign-in. They look alike in Outlook. Runbook
§4.4a has how each shows and what puts it right.

**Eight things about the guests' Windows**, worth knowing on any of them:

1. **Windows Terminal is the default console host, and it ignores `-WindowStyle Hidden`.** A
   `guest/Register-InteractiveTask.ps1` job then shows a terminal window and takes the keyboard focus while it runs.
   `host/Invoke-ExchangeSignIn.ps1` sets the documented per-user choice back to the Windows Console Host first
   (`HKCU:\Console\%%Startup`, `DelegationConsole` and `DelegationTerminal`), which honours it.
2. **The Start menu can be open at first logon, holding the focus**, and `SetForegroundWindow` alone does not take it back.
   The guest half presses Escape only when the foreground belongs to the shell's Start or search host, and takes the
   foreground by attaching to the holder's input.
3. **Two PowerShell Direct connections opened at once fail as a bad credential** - "The credential is invalid" - and each
   counts as a failed logon, against Windows 11's default lockout of 10 in 10 minutes. `Open-TestbedSession`
   (`host/TestbedPool.ps1`), through which every host script opens its session, tries a refused password twice more, 30 s
   apart, and then stops. A host script that needs a second channel into the guest opens one session and runs the second
   thing as a job inside the guest.
4. **Outlook's Object Model Guard comes back whenever Defender's signatures go stale - online or not.** An Allow/Deny prompt
   then stands at the first address a program reads, and a run ends on its time limit. `Update-MpSignature` clears it in
   about half a minute. `host/Invoke-ExchangeSignIn.ps1 -Mode Preflight` does that before every run and waits for Security
   Center to agree. The policy with which the offline guests answer that prompt is NOT set here: on a machine with internet
   it would let any program read addresses unasked.
5. **Outlook's start-up "Check out our new look" dialog blocks Quit() and the index.** It is an owned NetUI dialog ("Choose a
   theme for your Microsoft 365 apps", Office Theme, OK) over the explorer. Until it is answered OK - which keeps the current
   theme - Outlook does not register a new mailbox with Windows Search, and neither a Quit() nor a WM_CLOSE on its window ends
   it. `host/Restart-Guest.ps1` refuses a visible `NUIDialog` and names it. The settings of E2 keep the dialog away.
6. **Exchange adds the test account's mailbox to the profile a second time**, because the real mailbox has Full Access to it.
   That is a setting of the tenant, not of the VM, and it stays. On a new machine this entry comes before the test account
   itself is added, and so stands first, where it must not: E4 puts it last with `guest/Set-OutlookStoreOrder.ps1`. Runbook
   §4.4a has what it is and why no settings file names it.
7. **Right after a boot, and past Office's 30 days.** An Outlook started within about 80 seconds after a boot can meet the
   Object Model Guard's prompt although Defender is up to date, so the runner starts it here no sooner than 240 s after the
   boot (`-MinUptimeSeconds 240`). Past Office's 30 days every start of Outlook with a window raises Office's modal Activation
   Wizard before the Explorer window: `guest/Start-OutlookUnelevated.ps1` closes it with its own Close button and says so, and
   the runner's summary has the count (`MEDIA.md`, "The licence clocks").
8. **After a restart of the host the VM can wake without a network**, and that reads like a lapsed sign-in. Runbook §4.4a.

---

## 2. Two facts that govern everything else

**What a guest builds, it builds without a network.** That is the live suite, and it is built with the .NET SDK that
`guest/Install-DotnetSdk.ps1` installs, from the source and the packages that `host/Publish-LiveTierPayload.ps1` stages. The
Exchange VM, which has a network, builds it the same way. The server and the tools the other scripts drive are published on
the host by `host/Publish-GuestPayload.ps1` and copied in, which is why the guest's working directory holds `McpServer.zip`
and `Tools.zip`.

**PowerShell Direct lands in session 0, and Outlook can never finish starting there.** Everything that touches COM - the
corpus tool, the MCP server, the live suite - has to run in the console session. The way there is a scheduled task
registered with `LogonType=Interactive`, which `guest/Register-InteractiveTask.ps1` makes. Autologon is on
(`AutoAdminLogon=1`, user `vmadmin`), and that is what keeps a console session alive for the task to land in; on a guest
built from `guest/autounattend.template.xml` the answer file sets it.

**What a task or an elevated process prints does not reach the caller.** So the output goes to a file, and the caller reads
the file. Every script here does that.

---

## 3. The corpus parameters, and why they are committed

Each Outlook guest has a corpus: one large made-up mailbox in a data file of its own, built by
`guest/Build-Corpus.ps1` in section 1, step 8. Four values decide every item of it, so a rebuild with
the same four gives the same items, on any machine. `testbed.json` records them
(`corpusIdConvention.assigned`), `guest/Build-Corpus.ps1` has no default for any of them, and
`Tools/Checks/check-testbed-references.ps1` holds the record and the commands of step 8 equal.

| Corpus id | Guest | Indexed | Seed | Anchor | Items | Where it is |
| --- | --- | --- | --- | --- | --- | --- |
| `vm-indexed` | `OutlookAI-Indexed` | yes | 7777 | 2026-10-03 | 160,000 | the store `Corpus A`, `C:\OutlookAI-Tier\corpus-a.pst`, in both profiles |
| `vm-unindexed` | `OutlookAI-Unindexed` | no | 7777 | 2026-09-16 | 20,000 | the corpus profile's own store, `Outlook Data File`, in that profile only |

- **The anchor** is the moment the items are dated back from: the newest within minutes of it, the
  oldest four years before. The dates do not follow the clock, which is one reason why the guests'
  clocks stand still ("The date the guests are built at", section 1).
- **The indexed guest's corpus is 160,000 items on purpose.** The live tier times every index query
  against the largest indexed store and holds it to two seconds, which an idle machine meets on 20,000
  items whatever the code does. `host/New-LiveTestSettings.ps1` refuses a smaller one.
- **`corpus-plan` prints what a corpus will hold**, per folder, size class and age, and how many items
  each window selects. It opens no Outlook. `testbed.json` has that plan for `vm-indexed`, so that a
  right rebuild can be told from a subtly different one; the census after the build has to match it
  folder for folder. For `vm-unindexed` the census gives Inbox 10,912, Sent Items 4,964, Deleted Items
  2,461 and Junk Email 1,663.
- **The manifest is not committed.** It is the list of the EntryIDs a build made, megabytes of one
  machine's mailbox state. It is also the only thing that can remove a corpus from a store again:
  `corpus-teardown` deletes an item only when the manifest names its EntryID **and** its subject carries
  the corpus tag, and a folder only when the manifest names it and nothing is left in it. So copy it off the guest after every build, with `host/Copy-FromGuest.ps1`.

### What gates a build

`guest/Build-Corpus.ps1 -Execute` runs the plan, its own checks, `corpus-probe`, `corpus-build` and
`corpus-census`, and stops at the first that fails:

- **The profile has no mail account, and nothing overrides that.** A build makes unsent items in bulk,
  and an item that ends in the Outbox of a profile with an account is real mail on its way out. Any
  account refuses, not only one that delivers into this store, because every account can send an item
  that lives anywhere.
- **The default profile is that account-less one, Outlook is running and warm, and no `ImportPRF`
  waits** (section 4b-i). The tool logs on with the default profile, and the script wants an Outlook that
  has run for 180 seconds: one that had run for 75 did not always answer.
- **The store is a local data file** that `-Store` names, by four separate facts read over COM.
- **Placement, and then dates, verify on throwaway items.** The build takes the first way of each that
  works: `PostAsNote` for a store that is not the profile's default (Corpus A),
  `DraftsThenMoveWithSentFlag` for one that is, and `PropertyAccessorDates` for the dates.
- **The census finds the plan**: every folder read, the right count in the right folders, every item once,
  nothing left in Drafts or the Outbox, no probe item left behind. Its answer decides the build's exit code, because a
  build can report every item created while all of them sit in Drafts.

### When a probe fails

Nothing builds past a failed probe, because such a corpus looks right in Outlook and proves nothing.

- **Placement not achievable.** The items would stay in Drafts, where a search takes them for mail that is being written and
  goes by the time they were made, or in a place no person can see. Read `landedIn` under `placement probe` in the output:
  it names the folder each way left its item in. `Drafts` means Outlook still takes the item for unsent. A folder of another
  store means the target is not the profile's default store, where only `PostAsNote` stays in the target. `UNPROVEN` is no
  failure of the store: the folder's table was not read to its end, so run the probe again.
- **Dates not achievable.** An item without a received date falls outside every window, however wide, so
  no test that asks for a period would find one: it is not a corpus of new mail. Under `date fidelity
  probe` the output gives for each way what it `requested`, `wrote` and read back (`readBack`), and
  whether a filter on the date takes the item in (`daslIn`) and leaves it out (`daslOut`). A date that
  came back one time-zone offset away has already been tried again with a corrected value. One that
  reads back right while `daslIn` is false is a date the folder's table does not carry.
- **Placement is settled first.** A date probed on an item in the wrong folder cannot tell "the date
  does not select" from "the item is not there".

### Every guest has its own corpus id, and the manifest is named after it

A manifest is `corpus-<corpusId>.jsonl`, named after the corpus and not after the guest, and
`host/Copy-FromGuest.ps1` puts every guest's manifest in one folder. With one id on two guests there
would be two manifests for one name, and a corpus whose manifest is gone can never be removed again. So
the ids differ, by the property in which the guests differ. Neither id contains the other, so that a search for
one never selects the other, and neither has an underscore, which is a wildcard in Outlook's filters.

`Copy-FromGuest.ps1` refuses to replace a file that holds something else, unless `-Force` is given. That
is why the manifests stay in one folder: two corpora with one id collide there, where a person sees it.
Logs are the other case. They are the same kind of file from two machines, so they go to a folder per
guest, `<Destination>\<VMName>\`.

### A stale corpus is built again

The items keep their dates while the clock runs, so some weeks after its anchor a corpus has nothing
left in the narrow windows - and a test that asks for an empty window still passes. The live tier looks
for that before its first test, by the guest's clock, and refuses. On the frozen guests it never happens.
On the host `corpus-verify` makes the same check without Outlook, by the host's clock, so for a frozen
guest its answer is about today and not about a run.

**The repair is to remove the corpus and build it again with a newer anchor**: `corpus-teardown
--execute`, or the `.pst` deleted when it holds nothing else, and then `guest/Build-Corpus.ps1`. Only
the dates change with the anchor. The seed gives the same subjects, bodies and sizes as before.

---

## 3b. The settings file must declare a BYSTANDER, and the corpus store is one

The live tests of a guest read which store is which from its `live-test-settings.json`, which
`host/New-LiveTestSettings.ps1` renders from the guest's `liveTestSettings` in `testbed.json`. The renderer refuses what breaks
a rule below. Runbook section 1.3 has the stores and the reasons, 2.10 every field.

- **Without a bystander the live tests refuse to start.** `bystanderStoreDisplayNames` names the stores that the count
  tripwire watches and nothing writes to. The hub does not count, because the tests write there: with nothing else to watch,
  the count would say `0 failure(s)` whatever happened. No switch turns the refusal off.
- **The corpus store is declared a bystander too.** Every watched store that is neither the hub nor declared may get a draft
  of the identity tests, and a corpus must not. Its items carry a tag of their own, `[OutlookAI-Corpus]`, which the sweep
  after a run does not look for (`T1/CorpusTagSeparationTests` holds the two tags apart).
- **Declare only stores that the tier profile mounts.** A declared bystander that is not there is looked for, not found, and
  refuses the run. So the unindexed guest's corpus is in no settings file: only the corpus profile has it.
- **The identity store is watched and NOT declared.** With the hub, the bystander and the corpus taken out, it is the one
  store in which the identity tests may draft. Without it they write `PROVED NOTHING:` and go on. Build the identity account
  (section 1, step 7) then, and do not add `&Requires!=IdentityAccount` to the filter: that only removes the line.
- **Two lists say two things.** `expectedStoreDisplayNames` is every store that is watched. `indexedStoreDisplayNames` is
  the stores the index tests measure, in this order: the hub, the bystander, the corpus. On the unindexed guest it is empty,
  and every index test refuses there.
- **Every store but the corpus is named as an address under `.invalid`.** The corpus tool finds a small store in the index
  only through mail addressed to it, and only for a name that looks like an address.

The hub, the bystander and the identity store are filled by the generator, `corpus-build --population`, in step 8a of
section 1; their ids and seeds are in `testbed.json`, `corpusIdConvention.populations`, and what each holds is in runbook
section 3b.

---

## 4. Credentials

**Never in this repository: it is public, and what was in it once stays in its history.**

| What | Where it lives | How to create it |
| --- | --- | --- |
| Guest account password (PowerShell Direct, autologon) | `McpServer/OutlookAI.McpServer.Tests/live-fixtures/vm-credentials.json`, gitignored | **By hand, once, before the first `host/New-AnswerFile.ps1`**, in the main checkout: `{ "vmName": "", "username": "vmadmin", "password": "<a password you make up>" }`. Any password without `<`, `>` and `&` does, because only the test machines know it. The answer file makes the account with it, so there is nothing to set on a guest. `vmName` stays empty, because one account serves every machine (section 4a), and the name is `vmadmin`, because every guest script that writes refuses another. `host/Get-GuestCredential.ps1` is the only reader and its banner has the fields that are notes. The password never expires: `guest/Complete-FirstLogon.ps1` sets that at the first logon, and `host/New-AnswerFile.ps1` refuses a volume whose first-logon script does not (runbook section 4.5a) |
| Live-test machine coordinates (store names, manifest path, sink ports) | `McpServer/OutlookAI.McpServer.Tests/live-fixtures/live-test-settings.json`, gitignored | **On a test guest:** rendered by `host/New-LiveTestSettings.ps1` from `Testbed/live-test-settings.template.json` and the guest's `liveTestSettings` section of `testbed.json`, which can be public because a guest's stores are made up. **Anywhere else:** copy `Testbed/live-test-settings.example.json` and fill it in by hand. The renderer never writes into a `live-fixtures` directory on the host |
| The made-up mail accounts' password | sealed in the guest's profile by `New-TierProfile.ps1 -StoreSinkPassword` | Anything: the mail server on the guest asks for none |
| The Exchange VM's two Microsoft 365 sign-ins: address, password and authenticator secret of each | `McpServer/OutlookAI.McpServer.Tests/live-fixtures/exchange-credentials.json` (the real mailbox) and `exchange-credentials-ai-test.json` beside it (the test account), gitignored, the secrets readable by one Windows user on one PC | By the maintainer, with the lines in section 1d. Read only by `host/Get-ExchangeCredential.ps1`, in memory, at the moment of a sign-in; never printed, logged or written anywhere else |

`McpServer/**/live-fixtures/` is gitignored, and `Tools/Checks/check-testbed-references.ps1` fails when that rule stops
covering a path that is declared absent because it is machine-local: the credential file, the settings file and the corpus
manifest among them.

**Do not reset the guest password as an administrator once the mail accounts exist.** That destroys the account's DPAPI
master key, and with it the passwords Outlook has stored. Change it as the user, or run
`New-TierProfile.ps1 -StoreSinkPassword -Execute` again afterwards.

---

## 4a. Nothing guesses which guest you mean

Several machines stand side by side, and a script that picked one by itself would sooner or later act on the wrong one. So:

- **`-VMName`, or `-Name`, is mandatory** in every script under `host/` that changes one machine you have in mind. Leave it
  out and the script asks or fails. The publishing scripts take none: they only build here, and the copy-in names the
  machine.
- **The credential's `vmName` is empty**, which means "for any guest". `host/Get-GuestCredential.ps1` refuses a credential whose
  `vmName` names another machine, and with one account for all of them there is no wrong machine to protect.
- **A pool is one machine, copied.** `host/TestbedPool.ps1` lists each source with its copies: `OutlookAI-Build` with
  `OutlookAI-Build2` and `OutlookAI-Build3`, `OutlookAI-Indexed` with `OutlookAI-Indexed3`, `OutlookAI-Unindexed` with
  `OutlookAI-Unindexed3`. To take whichever of a pool is free is no guess. So `host/Invoke-TestsOnBuildVm.ps1` needs no name:
  it takes a build VM, refuses any name outside that pool, and looks at the computer name inside before it copies anything in.
  `host/Invoke-LiveTierOnGuest.ps1` takes `-VMName` or `-Kind`, and refuses neither given. `host/Invoke-ReleaseRehearsal.ps1`
  takes a free unindexed guest when none is named. `OutlookAI-Exchange` is in no pool and is never copied.
- **One script has a default: `host/Invoke-TestbedIdleSave.ps1`**, every machine of every pool and the Exchange VM. Its
  `-VMName` bounds what it may save and picks nothing, and the scheduled task calls it with no arguments. A machine missing
  from that list is never saved, so a new one goes into its pool in `host/TestbedPool.ps1` the day it is built.

---

## 4b. Profiles, PSTs and accounts WITHOUT the GUI

Everything of Outlook on a guest is made by script:

| What | How | Script |
| --- | --- | --- |
| Profile with **no mail account**, which the corpus tool requires | `outlook.exe /PIM <name>`, and then each store by name. `/PIM` names its own store `Outlook Data File` and leaves the default profile as it is. On a machine with no profile at all it also makes an empty one called `Outlook`, and makes that the default, so the tier profile comes first (section 1) | `guest/Add-OutlookPstStore.ps1` |
| **PST with an exact display name**, `@` included | `NameSpace.AddStoreEx`, which cannot name a store, and then a new name for the store's top folder, which `Store.DisplayName` follows | `guest/Add-OutlookPstStore.ps1`, `guest/Rename-OutlookStore.ps1` |
| **Default-profile switch**, with no prompt | `DefaultProfile` and `PickLogonProfile` under `HKCU\...\Outlook` | `guest/Set-DefaultOutlookProfile.ps1` |
| **A POP3 mail account, and its store** | A `.prf` that names no PST, with `ForcePSTPath` set: at the start that imports it, Outlook makes the store itself and binds the account to it (step 4c). It does that once per profile, so the second account's store is made apart and its account bound to it afterwards (step 7) | `guest/New-TierProfile.ps1`, `guest/Add-IdentityAccount.ps1` |
| The identity account's **signature** | the shipped `manage_signature` tool | `guest/Set-AccountSignature.ps1` |

`guest/New-OutlookProfile.ps1 -Verify` checks that a profile has no account, which the corpus profile needs, and
`guest/New-TierProfile.ps1 -Verify` checks the tier profile.

**Every one of them refuses on a machine that is no guest**: unless the session is `vmadmin`'s, the guests' autologon account
(section 2), and the computer name begins with `OAI-`, nothing is written. No switch turns that off; `-ExpectedUser <name>` is
for a guest with a second Windows account. They cannot tell one guest from another: that is for who opens the session.
`Tools/Checks/check-testbed-references.ps1` check 9 fails when a guest script that writes does not call its guard, or calls it
after its first write.

**In a self-test, never compare text with `-like`; use `String.Contains`.** PowerShell reads `[...]` in a pattern as a set of
characters: `$prf -like '*[Account1]*'` asks for any one of `A c o u n t 1`, and nearly every text has one. Every section
header of a `.prf` is in brackets, so such a test passes for the wrong reason. It is the trap of mailbox-safety rule 2
(`AGENTS.md`), where the same operator once matched nearly every subject of a real mailbox.

### 4b-i. `ImportPRF` is taken away after the import

`ImportPRF` under `HKCU\...\Outlook\Setup` names a `.prf`, and Outlook reads it at every start. The tier profile's carries
`OverwriteProfile=Yes`, so an import that ran again would make that profile anew, and every store attached since would be out
of it, its file left on the disk. On a guest with a corpus that looks as if the corpus had vanished. The identity account's
carries `Append` and would only add its account again.

**Outlook takes the value away itself, within about five seconds of the start that reads it.** Three things hold that,
whatever Outlook does: `New-TierProfile.ps1 -Verify` removes a value that is still there and names its own `.prf`, but only
once the import has run, because taking it away earlier cancels the import; `guest/Build-Corpus.ps1` refuses to build while
one is set, and `New-OutlookProfile.ps1 -Verify` warns of it; and `.\New-OutlookProfile.ps1 -ClearImportPrf -Execute`
removes it by hand.

### 4b-ii. Which routes to a profile, a store and an account fail, and how

Measured on Office LTSC 2024 (16.0.17932).

**The object model cannot make an account.** There is no `Accounts.Add`, and `Account.DeliveryStore` is read-only. MAPI cannot
either: an internet account is no message service, so `IMsgServiceAdmin` has nothing to make. What is left is a `.prf` file.

**What a `.prf` does and does not do:**

- It is ASCII without a byte order mark, with CRLF. It carries no password and no binary id. Passwords are kept with DPAPI,
  so only the same Windows user can store one.
- A property that the file's own mapping sections (6 and 7) do not name is written nowhere, without a word. The names in
  section 5 are those of Microsoft's sample for Office 2007 (learn.microsoft.com, "cc764475(v=office.12)").
- Every folder that it names has to be there. Outlook makes none.
- `ImportPRF` is ignored without a word while `FirstRun` or `First-Run` stands in `Outlook\Setup`.
- `OverwriteProfile=Yes` makes the profile anew, so every store that the file does not name is out of the profile, its file
  left on the disk. `OverwriteProfile=Append` adds to it.

**Where a POP3 account gets its store from** decides whether mail can come in:

| The `.prf` | What comes of it |
| --- | --- |
| names its data file as a service and as `DefaultStore` | the account is there and `Account.DeliveryStore` is empty: nothing can be delivered |
| names no data file, and `ForcePSTPath` (REG_EXPAND_SZ) says where files go | Outlook makes one store, `Outlook Data File`, at the start that first reaches the account, and delivers there |
| adds a second account with `Append` | the account is bound to the profile's default store and gets none of its own: Outlook makes a store only for a profile that has none |
| names two accounts with `Yes` | one store for both, and the store that was there is out of the profile |

So a second account gets a store of its own by hand (`guest/Add-IdentityAccount.ps1`): a store that Outlook made as the
default of a profile of its own, because only such a one has a real Inbox, attached with `AddStoreEx`, and then, with Outlook
closed, two REG_BINARY values in the account's own key below
`...\Outlook\Profiles\<profile>\9375CFF0413111d3B88A00104B2A6676`: `Delivery Store EntryID` (the store's `StoreID`) and
`Delivery Folder EntryID` (the `EntryID` of its Inbox). Microsoft documents neither. They work. A file that `AddStoreEx`
itself makes has no Inbox, and `GetDefaultFolder(6)` then hands back the store's hidden root: an account bound to that
delivers where nobody looks.

**Find a store by `Store.FilePath`, never by its name.** `AddStoreEx` type 2 is a Unicode file, type 3 the old ANSI one,
which loses characters. Once the call never returned and used a processor all the while; why is not known. Never end Outlook
then: go back to the checkpoint.

**`IProfAdmin` works and nothing uses it.** Its interface id is `{0002031C-0000-0000-C000-000000000046}`; with a wrong one
`QueryInterface` answers `E_NOINTERFACE`, which looks like an Office that lacks it. One run deletes a profile, from the
registry and until its checkpoint brings it back: `-EarlierPolicy` on the Exchange VM (runbook §4.24).

**A profile without an account that came from a `.prf` stops at "Email Account Setup" at every start.** One made with
`outlook.exe /PIM <name>` opens.

**`New-Item -Force` on a registry key that is there deletes every value in it.** Look whether it is there first.

**Not tried:** driving Outlook's account wizard through UI Automation.

---

## 4c. Every live run opts in - for that run, on its own machine

**On a test guest a live run is ONE call**, the counterpart of `host/Invoke-TestsOnBuildVm.ps1`. It tests a commit:

```powershell
pwsh -File Testbed/host/Invoke-LiveTierOnGuest.ps1 -Kind Indexed                        # this checkout's HEAD, every live test of whichever indexed guest is free
pwsh -File Testbed/host/Invoke-LiveTierOnGuest.ps1 -Kind Unindexed <commit-or-branch>
pwsh -File Testbed/host/Invoke-LiveTierOnGuest.ps1 -VMName OutlookAI-Indexed            # that guest and no other
pwsh -File Testbed/host/Invoke-LiveTierOnGuest.ps1 -Kind Indexed -FilterSuffix '&FullyQualifiedName~LiveShowMeTests'
pwsh -File Testbed/host/Invoke-LiveTierOnGuest.ps1 -Kind Unindexed -WithAddIn -FilterSuffix '&FullyQualifiedName~LivePaneTests'
pwsh -File Testbed/host/Invoke-LiveTierOnGuest.ps1 -VMName OutlookAI-Unindexed3 -Checkpoint CP-18B-OFFICE2021      # on Office LTSC 2021
pwsh -File Testbed/host/Invoke-LiveTierOnGuest.ps1 -Kind Unindexed -SignatureSettings GroupPolicy
pwsh -File Testbed/host/Invoke-LiveTierOnGuest.ps1 -Kind Indexed -SearchRepairs -FilterSuffix '&FullyQualifiedName~LiveSearchRepairTests'
```

Run it in the background: a full run of the indexed guest takes about 40 minutes, and first it waits at the gate (section 5b)
and for a guest. The script's own help has every parameter, and every step it takes: gate, build, lease, stage, prepare, run,
fetch, rest, report. On every path an Outlook guest goes back to its resting checkpoint, the guest is saved and the lease
given up. The Exchange VM is saved as the run left it (section 4e).

| Exit code | What it says |
| --- | --- |
| 0 | every test passed, and every proof of the suite's own |
| 1 | a test failed, a proof failed, Outlook crashed, or the filter selected nothing. The proofs are the sweep for items a test left and the count of every mailbox before and after |
| 2 | the commit did not build, or was not ready on the guest |
| 3 | nothing was tested: the gate, the lease, the VM or a time limit. Or the tests passed and the machine is not as the run was to leave it: not put back, not saved, or without the checkpoint that `-GreenCheckpoint` asked for. The first line of `summary.txt` says which |
| 4 | refused: the request itself, or no guest that could ever take it |

`summary.txt` and `summary.json` in `.work\guest-live-runs\<run>\` say why, and how many of the passed tests did their work,
wrote NOT RUN or PROVED NOTHING (runbook section 6). A crash of Outlook is there with its dump and the first reading of it
(runbook section 4.6).

**What the options are for:**

- **`-Kind`** takes whichever guest of that kind is free, the source or its copy. `-VMName` names one. Without either it
  refuses (section 4a).
- **`-WithAddIn`** puts the tested commit's add-in on the guest before Outlook starts. The checkpoint holds an older build of
  it, which is enough for the tests that only read its registry values, and not for `T2/LivePaneTests`, which drive it: without
  this option they print PROVED NOTHING. About three minutes more. `-WithoutAddIn` turns the add-in off for the run.
- **`-SignatureSettings`** `GroupPolicy`, `Preference` or `PreferenceNoOwnNew` makes a signature setting before Outlook
  starts, as an administrator would, and `NoSetting` makes none, as the control. The run is then the one test that holds
  OutlookAI to what Outlook itself inserts. With `-SignatureDialog` as well it is the test of Outlook's own Signatures dialog.
  Runbook section 4.14.
- **`-SearchServiceRequests`** lets a live test put Windows Search into a state on purpose: stop the service, or freeze or end
  the processes that fetch mail for it. The suite itself runs not elevated and may do none of that, so
  `guest/Serve-SearchServiceRequests.ps1` does it on request.
- **`-SearchRepairs`** is that and `guest/Set-SearchRepairTestState.ps1`, for `T2/LiveSearchRepairTests`, which break the
  search, repair it through `fix_search` and hold that it answers again. Select those tests alone, because beside others they
  write NOT RUN. Windows' question for administrator rights is answered with yes by a setting there, because nobody at a guest
  can answer it; one test has Windows ask and leaves the question unanswered, so a person's yes is the one step no run shows.
- **`-Checkpoint`** starts from another checkpoint. From one whose clock is not frozen the run restarts the guest and builds
  the hub again first (step 9a).

Everything an option changes on a guest goes with the restore at the end. So all but `-Kind` and `-Checkpoint` run from a
frozen checkpoint only, and never on the Exchange VM.

**The guests' clocks stand still.** Every run on them restores the checkpoint that `testbed.json`'s `frozenClocks` names,
`CP-24C-FROZEN-CLOCK` on `OutlookAI-Indexed` and `CP-18B-FROZEN-CLOCK` on `OutlookAI-Unindexed`: time synchronisation is off in
it, and its clock stands just after the guest's test data was built. So the data is as old in every run as in the first. Never
restart such a guest in a run, and never turn time synchronisation on: both bring the real date in. `host/Restart-Guest.ps1`
refuses a frozen guest, and the run goes on only when `host/Set-GuestClockFrozen.ps1 -Verify` says `FROZEN`. Runbook section
4.5.

### The opt-in

**No live test starts unless the run sets `OUTLOOKAI_LIVE_OPT_IN` to the computer name of the machine it runs on.** A settings
file is there for good, so it cannot say that a run is MEANT to reach a mailbox; a name filter typed without `Category!=Live`
selects live tests by accident. The opt-in says it, once per run, and the runner sets it inside the guest's task.
`LiveTestSettings.Load()` looks at it before anything else, and `T1/LiveRunOptInTests` proves from the compiled code that no
live class starts without it. Without it every live collection fails at its fixture with `LIVE TEST REFUSED`, and nothing
touches Outlook. `--list-tests` needs none.

- **The value is the computer name, not "1" or "true"**, so an opt-in carried to another machine opens nothing there. Spell it
  out, and do not paste `$env:COMPUTERNAME` into a script.
- **Set it in the session, for the run.** A value saved with `setx` or in System Properties is refused even on its own machine.
  Do not put it in a PowerShell profile either: nothing can detect that.
- **It changes nothing else.** It makes no test read-only and chooses no tests.

### The suite by hand, on a guest

The runner does all of this, and takes the lease and puts the guest back besides: an agent always uses the runner. This is
what it does on the guest, for finding out why a run goes wrong. In this order: restore the frozen checkpoint, stage the
commit, run `host/Set-GuestClockFrozen.ps1 -VMName <guest> -Verify`, start Outlook NOT elevated on the tier profile
(`guest/Start-OutlookUnelevated.ps1 -Profile OutlookAI-Tier`, over PowerShell Direct), and then on the guest:

```powershell
.\Register-InteractiveTask.ps1 -RunLevel Limited -TimeoutSeconds 7200 -Script @'
$env:OUTLOOKAI_LIVE_OPT_IN = 'OAI-INDEXED'   # THIS guest's computer name - $env:COMPUTERNAME prints it
Set-Location C:\OutlookAI-Q5\src
dotnet test McpServer\OutlookAI.McpServer.Tests\OutlookAI.McpServer.Tests.csproj -c Release --logger "console;verbosity=normal" --filter "Category=Live&Requires!=DelegateStore&Requires!=CachedExchange"
'@
```

- **The filter** on `OAI-UNINDEXED` also carries `&Requires!=SearchIndex`. `T2/LiveRunFilters.cs` derives both, and
  `T1/LiveTierInventoryTests` fails when a copy, this one included, says less. Runbook section 5 has what each word means.
- **`-c Release`** is the build that step 8b made; without it `dotnet test` builds a second one beside it.
- **`-RunLevel Limited`, always.** Without it the task is elevated, and so is the Outlook that the suite starts. An elevated
  Outlook feeds Windows Search nothing, and every test that waits for the index to show a mail would wait for ever. The suite
  and the Outlook it drives must run at one level: across two, COM does not attach and window messages are dropped.
  `Register-InteractiveTask.ps1` warns when an Outlook of the other level runs, and a Limited job that comes up elevated all
  the same ends with exit 4. Nothing in the live suite needs elevation.
- **Keep `--logger "console;verbosity=normal"`.** Without it a run that works and one that hangs print the same.
- **A stopped run sweeps nothing.** What its last test made stays in the mailbox, until the next restore on a guest, and until
  the next run on the Exchange VM. So stopping a run is a decision about the mailbox as well.

---

## 4d. The PC that holds the machines runs NO live test

**Not even a read-only one: its Outlook holds real mail.** The PC's own settings file declares no `machineProfile`, which reads
as `Production`, and `LiveTestSettings.Load` refuses a Production profile before any fixture counts a mailbox, attaches to
Outlook or starts an MCP server (`T1/LiveRunOptInTests`). **Never edit that settings file to get past it, never declare it
`Portable` or `ExchangeGuest`, and never set the opt-in there.**

Beneath the refusal stand guards that a Production profile would still meet, should it ever get past: a write allowlist that
refuses every store (`T2/LiveWriteAccess.cs`), and a client of the MCP server that refuses every tool not classified as
read-only (`T3/McpToolWriteClassification.cs`).

**A release** is not held up by the live tests. What no automated test reaches is a short list done by hand:
`Docs/release-manual-checks.md`.

## 4e. The Exchange VM: the live tests in the test account

**The tests write in the test account, and nowhere else.** The other mailbox is real and holds real mail; it is only read.
Nothing may be sent to anybody but the test account itself. A checkpoint takes nothing back on the server, so what keeps the
real mailbox safe is code: who may be written to, whom a mail may go to, a marker on every item a run makes, and a sweep that
deletes by tag AND marker, here and on the server. Runbook section 4.4 has each rule.

**A run is one call**, of the guests' runner:

```powershell
pwsh -File Testbed/host/Invoke-LiveTierOnGuest.ps1 -VMName OutlookAI-Exchange [<commit-or-branch>]
```

It restores NO checkpoint: it goes on as the last run left the machine, because a restored `.ost` is older than the server's
mailbox. `-Checkpoint <name>` restores one, restarts Windows and sets the `.ost` files aside first. In order the runner
copies the commit in, pauses Windows' own updates, stages it, sets the test account to keep all its mail on the PC, starts
Outlook NOT elevated, no sooner than 240 seconds after the boot, runs `host/Invoke-ExchangeSignIn.ps1 -Mode Preflight` (the
network, Defender's signatures, both sign-ins; section 1d), reads Office's licence, records the run's marker and runs the
tests. Afterwards Outlook is closed, the account's own period stands again, and the VM is saved.

**What it runs.** Its filter is
`Category=Live&Requires!=LocalSignatures&Requires!=DelegateStore&Requires!=GeneratedPopulation&Requires!=IdentityAccount&Requires!=ProbePopulation&Requires!=PstStore&Requires!=SharedMailbox`
(`LiveRunFilters.ExchangeTestAccount`): every live test, read and write, except what the VM cannot do. It leaves out the tests
that write a signature, because Office can copy one into the mailbox, where no sweep finds it; those of somebody else's
mailbox, which have runs of their own below; and those that need the Outlook guests' made-up data, an identity account or a
data file. Once Office's days are over, Outlook creates no item, and the runner keeps to the tests that write nothing:
`Category=Live&Requires!=LocalSignatures&Requires!=DelegateStore&Requires!=GeneratedPopulation&Requires!=IdentityAccount&Requires!=ProbePopulation&Requires!=PstStore&Requires!=SharedMailbox&Writes=Nothing`.
Its first line then says NARROWED BY OFFICE'S LICENCE. How those days start again: runbook section 4.4a.

**The other runs there**, where `<name>` is the newest checkpoint, the last of `testbed.json`'s `exchangeVm.checkpoints`:

| What for | How | More |
| --- | --- | --- |
| a mailbox that is not one of the user's own accounts | `-SharedMailboxSeeds`, then `-SharedMailboxName '<its display name>'`, then an ordinary run with `-Checkpoint <name>`, which brings the VM's own Outlook profile back | runbook section 4.21 |
| settings that an earlier OutlookAI locked come free by themselves | `-EarlierPolicy -Checkpoint <name>`; the next run names `-Checkpoint` too | runbook section 4.24 |
| Windows' updates, all at once, every 35 days | `-UpdateWindows -Checkpoint <name> -GreenCheckpoint <the next one's name>` | runbook section 4.23 |
| does the older mail come when an account is set to keep all its mail | `-RunTimeoutMinutes 240 -FilterSuffix '&FullyQualifiedName~LiveOlderMailTests'` | below |

**`T2/LiveOlderMailTests`** sends the test account twelve mails, dates them back ten to three hundred days, has Outlook drop
them from the PC with the shortest period, and then sets "All", as the repair `keep_all_mail` does and by the same writer. It
waits 15 minutes for them to come by themselves, and then shows their folder in Outlook, which is what a refused search
advises. In one run of three they came by themselves, within three minutes; in one only after their folder was shown, within
11 seconds; in one not within 45 minutes. So "NOT SHOWN" is a result, and no failure. It restarts Outlook three times and puts back
the period it found. A run that is cut off can leave the shortest period: the next one then names `-Checkpoint`. It writes NOT
RUN beside other tests, so select it alone.

**The read-only run**, for a settings file that declares `machineProfile` `ExchangeGuest`. Every write is refused under it, in
the process and over the MCP server alike. The runs in the second and the third Outlook profile above use it. By hand it
takes only the tests that need a cached Exchange mailbox and write nothing, on the guest, with a lease, once
`host/Invoke-ExchangeSignIn.ps1 -VMName OutlookAI-Exchange -Mode Preflight -RepoRoot <main checkout>` has ended with 0:

```powershell
.\Register-InteractiveTask.ps1 -RunLevel Limited -TimeoutSeconds 3600 -Script @'
$env:OUTLOOKAI_LIVE_OPT_IN = 'OAI-EXCHANGE'
Set-Location C:\OutlookAI-Q5\src
dotnet test McpServer\OutlookAI.McpServer.Tests\OutlookAI.McpServer.Tests.csproj -c Release --filter "Category=Live&Writes=Nothing&Requires=CachedExchange&Requires!=DelegateStore"
'@
```

All three filters here are derived by `T2/LiveRunFilters.cs`, and `T1/LiveTierInventoryTests` fails when a copy differs.
**No filter compares a trait with `None`**: to the test runner every test that does not carry a trait has the value `None` for
it, so `Key=None` selects every test that never named the key.

---
## 5. What is in here

Every script's own help, at its top, says what it does, what it refuses and what it was measured on. `host/` runs on the PC,
`guest/` on a machine. Many have a `-SelfTest`, which needs no Outlook and no VM of its own; it runs on the build VM (section 1c).

**The data:**

| Path | What it is |
| --- | --- |
| `testbed.json` | The machines' parameters, which the scripts and tests read: the corpus and population ids with their seeds (section 3), the build VM, the pools, the frozen clocks, the Exchange VM, and each guest's live-test settings |
| `media/media.json`, `media/*.xml` | The list of install files with address, size and hash, and the Office configurations (`MEDIA.md`) |
| `live-test-settings.template.json` | The settings file of a guest with tokens for its values, which `host/New-LiveTestSettings.ps1` fills |
| `live-test-settings.example.json` | The same file filled in with placeholders, every field present, for a person who writes one by hand. Every address in it is under `.invalid` |
| `live-test-settings.synthetic.json` | The values of a guest that does not exist, with which the renderer's self-test and `T1/LiveTestSettingsTemplateTests` fill the template |
| `live-test-settings.refused.json` | Settings that the live tests refuse, one for each rule of their loader. `T1/LiveTestSettingsTemplateTests` hands them to the loader and the renderer's self-test to the renderer, and both must refuse |

**Building a machine, on the PC:**

| Script | What it does |
| --- | --- |
| `host/Get-TestbedMedia.ps1` | Fetches the install files, checks each against its hash, and makes the disc images Office is installed from |
| `host/New-AnswerFile.ps1` | Fills the answer file with the guest's password and packs it as a small disc image (section 1b) |
| `host/New-TestbedVm.ps1` | Creates a VM and starts Windows' setup; `-CompleteInstall` waits for the end of it, takes the first checkpoint and deletes the answer disc (section 1b) |
| `host/Publish-GuestPayload.ps1` | Builds the MCP server and the corpus tool, and zips them for a guest |
| `host/Publish-LiveTierPayload.ps1` | Stages the suite's source and every NuGet package it uses, for a machine without a network |
| `host/Publish-AddInPayload.ps1` | Builds the add-in from a commit, never from the working tree, with the product's own installer around it, and a list of hashes the guest checks. It registers nothing in the PC's own Outlook and proves that afterwards. `-WithServer` puts the MCP server in as well |
| `host/Copy-ToGuest.ps1` | Copies files into a guest over PowerShell Direct |
| `host/Copy-FromGuest.ps1` | Copies results, logs and the corpus manifest out. It refuses to replace a file that holds something else, unless `-Force` (section 3) |
| `host/New-LiveTestSettings.ps1` | Renders a guest's `live-test-settings.json` and refuses one the live tests would refuse (section 3b) |
| `host/Restart-Guest.ps1` | **The only way to restart a guest.** It quits Outlook first, attached at Outlook's own level, refuses when a dialog, an open mail or a full Outbox is in the way, and restarts without force. It refuses a frozen guest; `-Refreeze` is for building one (section 1) |
| `host/Set-GuestClockFrozen.ps1` | `-Verify` looks whether a guest stands on its frozen clock, before every run; `-Execute` makes the frozen checkpoint (section 1, step 9a) |
| `host/New-TestbedClone.ps1` | Copies a machine at the checkpoint its runner restores, into its pool. A copy keeps its source's computer name, account and stores. Never `OutlookAI-Exchange` |
| `host/Get-GuestCredential.ps1` | The one reader of the guest account's password (section 4) |
| `host/Get-ExchangeCredential.ps1` | The one reader of the Exchange VM's sign-ins, in memory; `-TotpCode` makes a code (section 1d) |
| `host/Invoke-ExchangeSignIn.ps1` | Signs the Exchange VM's Outlook in by typing at the VM's keyboard, looks before every run whether both accounts are signed in (`-Mode Preflight`), and signs the test account in to Outlook on the web and out again (section 1d) |

**Building a machine, on the guest:**

| Script | What it does |
| --- | --- |
| `guest/autounattend.template.xml` | The answer file, with placeholders where the password goes |
| `guest/Complete-FirstLogon.ps1` | At the first logon, what an answer file cannot say: the languages, the home location, the password's term, no sleep, no defragmentation |
| `guest/Register-InteractiveTask.ps1` | Runs a script in the console session and brings its output and exit code back. Everything that touches Outlook goes this way. Elevated unless `-RunLevel Limited` (section 2) |
| `guest/Set-OfficeFirstRunSuppressed.ps1` | Keeps Office's first-run dialogs, the new Outlook and AutoArchive away: on a machine nobody looks at, a dialog is a hang |
| `guest/Set-OutlookProgrammaticAccess.ps1` | Answers Outlook's "A program is trying to access email address information" by policy, on the offline guests. `-Verify` reads an address in a time limit and fails on a prompt |
| `guest/New-TierProfile.ps1` | Makes the profile the live tests use, with its POP3 account; `-StoreSinkPassword` stores the account's password, `-Verify` checks the account has its store |
| `guest/tier-profile-forcepst.prf` | The `.prf` that imports |
| `guest/Add-IdentityAccount.ps1` | Gives that profile its second account with a store of its own, in phases between which Outlook is closed or running (section 1, step 7) |
| `guest/identity-account.prf` | The `.prf` that adds it |
| `guest/Add-OutlookPstStore.ps1` | Attaches a PST to the profile Outlook runs, under an exact name |
| `guest/Rename-OutlookStore.ps1` | Gives a store an exact name |
| `guest/Set-DefaultOutlookProfile.ps1` | Makes a profile the default, with no prompt; `-CreateEmpty` makes an empty one first. The corpus tool logs on with the default profile, whatever Outlook runs |
| `guest/New-OutlookProfile.ps1` | `-Verify` checks a profile without an account, `-ClearImportPrf` takes a waiting import away (section 4b-i) |
| `guest/Set-AccountSignature.ps1` | Gives an account its signature through the shipped `manage_signature`. One that exists keeps its text and is made the default; to change its text give `-BodyHtml` and `-BodyRtf` beside `-BodyText` |
| `guest/Install-MailSink.ps1` | Installs the mail server on the guest's own address from the staged file. `-Verify` proves the round trip over SMTP and POP3, in mailboxes of its own |
| `guest/Install-DotnetSdk.ps1` | Installs the .NET SDK from the staged file, and ends in `TEST-READY` only when it has built the suite, listed its tests and run a class of them |
| `guest/Install-OutlookAIAddIn.ps1` | Installs the add-in (`-Phase Install`, elevated) and starts Outlook once (`-Phase FirstRun`, not elevated); ends in `ADDIN-READY` when the add-in wrote its values after that start and answers a call |
| `guest/Set-OutlookIndexingDisabled.ps1` | Takes Outlook out of the Windows Search index, or puts it in with `-Enable`, and asks Windows Search itself which of the two is true. The order it takes matters: rule, wait for the rows to go, policy, restart of the service |
| `guest/SearchCrawlScope.cs` | Not a script: the COM interfaces of Windows Search that it compiles. Has to lie beside it |
| `guest/Build-Corpus.ps1` | Builds the corpus: looks, plans, probes, builds and counts (section 3) |
| `guest/Reset-HubPopulation.ps1` | Builds the hub's mails again against the present time, before a frozen checkpoint (section 1, step 9a; runbook section 3b) |
| `guest/Start-OutlookUnelevated.ps1` | Starts Outlook on a profile, NOT elevated, and returns once its window is up. Only such an Outlook feeds the index |
| `guest/Set-GuestClockHold.ps1` | Turns off Windows' hourly look at the hardware clock, which would bring the real time into a frozen guest |
| `guest/Set-OutlookCrashDumps.ps1` | Has Windows keep a full dump when Outlook or Word crashes. The live runner arms it in every run |
| `guest/Connect-ExchangeAccount.ps1` | The guest's half of a sign-in: finds the page and holds the focus on the one field while the host types. It never gets a secret |
| `guest/Set-OutlookStoreOrder.ps1` | Puts the copy of the test mailbox that Exchange adds behind the account's own (section 1d, E4) |
| `guest/Set-WindowsUpdates.ps1` | Pauses Windows' own updates on the Exchange VM, and installs them in the one planned moment (runbook section 4.23) |

**Running tests:**

| Script | What it does |
| --- | --- |
| `host/Invoke-TestsOnBuildVm.ps1` | The suite without the live tests, and every self-test, of a commit, on a build VM (section 1c) |
| `guest/Invoke-BuildVmRun.ps1` | Its half on the VM, copied in for every run. It runs on a computer called `OAI-BUILD` and nowhere else |
| `host/Invoke-LiveTierOnGuest.ps1` | The live tests of a commit, on a guest or the Exchange VM (sections 4c and 4e) |
| `guest/Set-SignatureSettings.ps1` | For `-SignatureSettings`: the signature setting, made before Outlook starts (runbook section 4.14) |
| `guest/Measure-SignatureDialog.ps1` | For `-SignatureDialog`: reads what Outlook's own Signatures dialog allows, and presses nothing but Cancel |
| `guest/Serve-SearchServiceRequests.ps1` | For `-SearchServiceRequests`: does to Windows Search what a test asks for by file |
| `guest/Set-SearchRepairTestState.ps1` | For `-SearchRepairs`: two small services that depend on Windows Search, and administrator rights without a question. It has no undo but the restore |
| `guest/Measure-OfflineWindow.ps1` | On the Exchange VM: sets in the profile how much mail the test account keeps on the PC, and reads it from Outlook's own dialog. The runner uses it around every run (runbook section 4.23) |
| `guest/Reset-OutlookOfflineStore.ps1` | On the Exchange VM: sets the `.ost` files aside after a checkpoint was restored, has the index built again and waits for it |
| `host/Read-CrashDump.ps1` | Reads a crash dump with what Windows has: the exception, the module, the stack. The live runner runs it on every dump (runbook section 4.6) |
| `host/Invoke-ReleaseRehearsal.ps1` | The release candidate as people get it: the released version on a guest updates itself to the candidate, the candidate to a later version, and more cases by name (runbook section 4.19) |
| `guest/Measure-ReleaseRehearsal.ps1` | Its half on the guest |
| `guest/RehearsalPractice.ps1` | The phases in which the candidate updates itself to a later version, and those of the practice cases, loaded by the one above |
| `guest/OpenChat.cs` | Not a script: the stand-in for the AI services that those cases talk to |

**Shared by the scripts, not run on their own:**

| Script | What it holds |
| --- | --- |
| `guest/ScriptHelpers.ps1` | What the scripts of this repository share, one copy of each. A guest script that uses it needs it beside itself. A script that travels alone carries a copy marked `# travels-alone:`, and `Tools/Checks/check-powershell-51.ps1` check 4 holds every copy to this file |
| `guest/GuestOutlook.ps1` | The form of a PST path, and a session with the running Outlook, for the scripts that make profiles and stores |
| `guest/OutlookDialogUia.ps1` | Opens, reads and closes Outlook's own dialogs through UI Automation |
| `guest/McpStdioClient.ps1` | Starts an MCP server and talks to it over its standard input and output |
| `guest/StagedLiveTestSettings.ps1` | Reads a field of the settings a run staged on the guest |
| `guest/Test-GuestScripts.ps1` | The self-test of the guest scripts that have none of their own, and of what holds for every guest script. The build VM runs it |
| `host/OwnEditionModules.ps1` | Loads the running PowerShell's own copies of two modules: Windows PowerShell 5.1 started from PowerShell 7 finds 7's, and cannot use them |
| `host/AddInBuild.ps1` | The guards around a build of the add-in, for the two scripts that may build it |
| `host/PackageFeedStore.ps1` | The NuGet packages of a commit, staged once for every checkout. A change to what `host/Publish-LiveTierPayload.ps1` puts in `NuGet.zip` needs a higher `$PackageFeedSchema` |
| `host/RunCopies.ps1` | What a run leaves that its commit can make again, and how it goes (section 1c) |
| `host/Clear-RunCopies.ps1` | The same by hand. This one is run: without `-Execute` it says what would go |
| `host/TestbedMedia.ps1` | The list of install files, and the disc images |
| `host/TestbedPool.ps1` | The pools, the line that runs wait in, and the few narrow questions asked of Hyper-V |

**A `<Name>.SelfTest.ps1` is the self-test of the script beside it, and has no row here.** It is run through that script, with
`-SelfTest`. `ScriptHelpers.SelfTest.ps1` alone is run by its own name, because `guest/ScriptHelpers.ps1` takes no parameters.

Section 5b has the table of the lease, the idle saver and the gate.

---
## 5b. Idle VMs are SAVED, and a run starts only while the PC has room

**A test machine that nothing uses is saved to disk: not left running, and not paused.** `Save-VM` writes its memory to disk
and frees the PC's. `Suspend-VM` gives back the processors only, and keeps the memory. A saved machine is back sooner than one
that starts, with Outlook still open. It costs about its memory in disk space. No test machine starts with the PC
(`AutomaticStartAction Nothing`), and a restart of the PC saves each (`AutomaticStopAction Save`): `host/New-TestbedVm.ps1`
makes them that way.

**Whoever uses a machine declares it, with a lease**, and renews the lease while it works. Whether a machine is in use cannot
be seen from its processor: a live run spends much of its time waiting for Outlook, and a guest saved in the middle of a call
gives a test that timed out for no visible reason.

    pwsh -File Testbed/host/Set-TestbedLease.ps1 -VMName OutlookAI-Indexed -Minutes 45 -Reason 'live tier'
    # ... the work, with the same command again before the time is over ...
    Save-VM -Name OutlookAI-Indexed
    pwsh -File Testbed/host/Set-TestbedLease.ps1 -VMName OutlookAI-Indexed -Release -Reason 'live tier'

`Set-TestbedLease.ps1` never takes or releases a live lease that its holder still has: it refuses, and says whose it is and
until when. The `-Reason` tells a lease's owner, so none is taken without one: renew and release it with the same. A lease
that a script took, only that run of the script renews and releases while it goes, whatever reason you give. A lease that
has expired, or whose script has ended, anyone may take over. Keep a lease of your own short and renew it: when nobody
releases it, the machine stays awake until it expires.

**The backstop is a scheduled task, `OutlookAI-TestbedIdleSave`.** Every 15 minutes it saves each test machine that runs, has no
live lease and has been up for more than 10 minutes. It only ever saves: it starts, stops, restores and deletes nothing. Saving
does not harm a frozen guest between two runs, because every run restores its checkpoint. In the middle of a build it does:
after the save Windows sets the clock to the real date (section 1, "The date the guests are built at").

| Script | What it does |
| --- | --- |
| `host/Set-TestbedLease.ps1` | Takes, renews or releases a lease |
| `host/TestbedLeasePath.ps1` | Where leases stand, `%SystemDrive%\OutlookAI-Testbed\leases\`, and how one is read. Loaded by every script that needs to know, so they cannot disagree |
| `host/Invoke-TestbedIdleSave.ps1` | The saver, over every machine of every pool and the Exchange VM. `-WhatIf` says what it would save |
| `host/Invoke-TestbedIdleSave.vbs` | The task's action: starts the saver hidden. A task that starts PowerShell itself opens a console window, which takes the keyboard from whoever works at the PC |
| `host/Register-IdleSaveTask.ps1` | Registers the task, for the account that runs it, without administrator rights |
| `host/TestbedLoad.ps1` | The gate below: its limits, its measurements and its files. Its help has the reasons and what was measured |
| `host/Set-TestbedPause.ps1` | The pause switch |

**The gate.** With every test machine at work at once, and no gate, a PC with 32 logical processors was 82 to 100 % busy:
everything else on it slowed down, and every run took about twice as long. So both runners and `host/New-TestbedClone.ps1
-Execute` start only when all of this holds, and wait otherwise:

* **The pause switch is off.** It is for when a person needs the PC. Runs that go on finish; nothing new starts:

      pwsh -File Testbed/host/Set-TestbedPause.ps1 -On -Reason 'gaming'
      pwsh -File Testbed/host/Set-TestbedPause.ps1 -Off
      pwsh -File Testbed/host/Set-TestbedPause.ps1          # is it on; the load; what waits and runs

* **The PC was less than 70 % busy over the last 30 seconds**, with work at normal priority or above. Work below that does not
  count, because Windows takes a processor away from it as soon as anything else wants one. A machine that another run took in
  the last 120 seconds counts at its full size on top, because its load does not show yet.
* **The test machines in use hold at most half of the PC's logical processors, with the new one.** With 32 that is 16: two
  Outlook guests and a build VM, for example. In use is a machine with a live lease. One may always start while none is in use.
* **The PC's free memory covers the new machine and what those in use will still take, and 16 GB more.** A build VM and an
  Outlook guest count as 6 GB, the Exchange VM as 8.
* **No run that came earlier has to wait longer for it.** All runs stand in one line, whatever kind of machine they want. A
  later one passes one that waits only when that one would still fit as soon as the first of the machines at work is free.

A run that waits holds no machine, says once a minute what it waits for and since when, and gives up after
`-QueueTimeoutMinutes` or `-LeaseWaitMinutes`, 480 minutes each, with exit 3: not tested. `New-TestbedClone.ps1` waits 120
minutes at the gate and 120 for its source, and then ends with exit 1. Nothing of this runs in the
background. What agents start on the PC, the builds of a run with it, runs below normal priority; the runners themselves go to
normal while they hold a machine, or each small step waits for a processor with the machine held.

**Leave the scripts under `Testbed/` as they are in a checkout whose run has not ended**, a run that waits included. The
runner is read once, when it starts, and the scripts it calls each time it calls them. So a `git checkout` or `git rebase`
meanwhile gives it new ones it does not fit, and it can end with exit 3, or wait on, because of that alone.

**When something cannot be read, the answer is the one whose mistake shows:**

* a lease that cannot be read protects nothing. Its machine is saved, which is seen at once and undone by starting it, where the
  other way round one broken file would keep a machine awake for ever;
* the saver stops with an error when it cannot ask Hyper-V, and does not report that nothing was idle;
* a pause file that cannot be read counts as on, and the run names the file to delete;
* a load that cannot be measured lets the run start, and the run says that it went without the limit.

**Compare a time from a JSON file by its Unix seconds, never by its ISO text.** `ConvertFrom-Json` makes a `DateTime` of an ISO
text and loses its zone, and `ToUniversalTime()` then shifts a UTC time by the PC's offset: a lease that was just written reads
as expired hours ago. A lease and a frozen clock in `testbed.json` carry both forms, and scripts read the number.

---
## 6. What a new PC has to bring, and what nobody has tried

**This is the whole list of what a new PC needs and a clone of this repository does not give.** With it, every test machine is
built from an empty disk by the lists in this file: the two Outlook guests in section 1, the build VM in 1c, the Exchange VM
in 1d.

**The PC:**

* Windows 11 Pro or better with Hyper-V on, and an account in the local group "Hyper-V Administrators" (log on again after
  joining it). Nothing in `host/` asks for administrator rights.
* Memory: a build VM has 6 GB and the Exchange VM 8 GB. An Outlook guest starts with 12 GB and then takes what it needs, which
  the gate (section 5b) counts as 6. The gate keeps 16 GB free beside them all, always.
* Processors: a build VM and the Exchange VM have 4, an Outlook guest 6. The test machines may hold half of the PC's, so it
  takes 12 logical processors to run one Outlook guest within the limit. With fewer it still runs, when no other machine does.
* Disk: about 45 GB for a build VM and 25 GB for each clone of it. An Outlook guest and the Exchange VM grow with their
  checkpoints, to 140 to 240 GB each.
* The programs `MEDIA.md` lists under "The programs on the PC that builds": PowerShell 7, Git and the .NET SDK for a build VM,
  and Visual Studio with the Office workload and Inno Setup 6 for the add-in on the other machines.
* `host/Register-IdleSaveTask.ps1` once, after the first machine is there: it saves a machine nobody uses (section 5b).
  `%SystemDrive%\OutlookAI-Testbed\`, where leases and logs stand, the scripts make themselves.

**What is fetched: the install files.** `host/Get-TestbedMedia.ps1 -Execute` gets all but one of them; the Windows image is got by
hand from Microsoft's page. `MEDIA.md` has each with its address, version, size and hash, and what to do when one is no
longer offered. No Office configuration needs a product key.

**What is chosen or made by hand, once:**

* the guest account's password, in `vm-credentials.json` (section 4);
* for the Exchange VM alone, two mailboxes at Microsoft 365 and their sign-ins, which only the maintainer has: section 1d,
  "What this repository cannot hold".

**What only the maintainer's PC has, and no test machine needs:** the certificate a release is signed with, and the list of
personal data that `Tools/Checks/check-personal-data.ps1` reads (`AGENTS.md`). Without the list, a run on the build VM says so
on its first line and goes on; a release refuses.

**Nobody has tried a 32-bit Office.** Every machine with Office has the 64-bit one, by configuration. The suite itself has
to run as a 64-bit program, because Windows Search's provider `Search.CollatorDSO` needs that; whether Office does as well
is untested.

**Leave Microsoft Defender as Windows sets it up**: no exclusion, real-time scanning on, which is how the guests
run (runbook section 8 item 6).

What the live tier itself still has open is runbook section 8.

---
## 7. Keeping this honest

`Tools/Checks/check-testbed-references.ps1` holds this folder and its documents together. It runs in every release, beside the
other guards and under both PowerShells, and by hand from any checkout. It fails when:

1. a tracked document names a path of this repository that does not exist, and the path is not on the check's list of files
   that are absent on purpose;
2. a file that is absent on purpose is no longer ignored by git, so that the next commit could publish it;
3. a corpus in `testbed.json` and the command of section 1 that builds it do not agree, or `guest/Build-Corpus.ps1` has a default
   for what names a corpus;
4. a script in this folder is in none of the tables of sections 5 and 5b, or they name one that does not exist;
5. a script in this folder does not parse;
6. something that looks like a password stands in a tracked file here;
7. the answer file's template holds anything but placeholders where the password goes, or a filled `autounattend.xml` is
   tracked. The check before this one does not see a password there: in an answer file it is `<Value>...</Value>`, which does
   not read as an assignment;
8. the live-test settings disagree: the template holds more than tokens; its fields are not those of
   `live-test-settings.example.json`, of each guest's section in `testbed.json` and of `live-test-settings.synthetic.json`; the
   folder `host/New-LiveTestSettings.ps1` copies to is not where `host/Publish-LiveTierPayload.ps1` builds the suite; a
   `live-test-settings.json` is tracked; or an address in the example or the synthetic file does not end in `.invalid`, because
   an address that can exist may be somebody's;
9. a guest script that writes - the registry, a mailbox through Outlook, a task, a service, a setting of Windows, a program it
   starts - does not check first that it is on a guest (section 4b).
