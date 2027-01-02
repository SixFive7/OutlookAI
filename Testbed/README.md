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

**Hold a lease the whole time** (section 5b): `host/Set-TestbedLease.ps1 -VMName <guest> -Minutes 240 -Reason
'<why>'`, and take it again before it ends. Without one the idle saver saves the guest in the middle of a step.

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
built against the minute it is built in. Step 9a prints or reads all six. Any other date would need new anchors in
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

All of them, because they need each other, with `McpServer/OutlookAI.Core/AddIn/NativeWindows.cs` beside them, which the
scripts that look at windows compile; and from a prompt, because `pwsh -File` hands over a list of files as one name.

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
3 minutes, any time before). All three build a commit, HEAD unless told otherwise:

```powershell
pwsh -File Testbed/host/Publish-GuestPayload.ps1
pwsh -File Testbed/host/Publish-LiveTierPayload.ps1
pwsh -File Testbed/host/Publish-AddInPayload.ps1
```

Each ends by printing where its archives are and the `Copy-ToGuest.ps1` lines for them. `AddIn.zip`, `McpServer.zip`,
`Tools.zip`, `Source.zip` and `NuGet.zip` go to `C:\OutlookAI-Q5`; `vstor_redist.exe`, the Inbucket archive and the
.NET SDK's installer go to `C:\OutlookAI-Q5\media`.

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
It ends `INDEXED`:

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

On the host, an ordinary checkpoint, and the frozen one from it, under the name the table above gives:

```powershell
Checkpoint-VM -Name <guest> -SnapshotName CP-04-READY-TO-FREEZE
pwsh -File Testbed/host/Set-GuestClockFrozen.ps1 -VMName <guest> -FromCheckpoint CP-04-READY-TO-FREEZE -NewCheckpoint <CP-24C-FROZEN-CLOCK or CP-18B-FROZEN-CLOCK> -Execute
```

It turns time synchronisation off in the checkpoint, proves it by restoring it, prints its instant and leaves the
guest saved. Put the six values in the guest's `frozenClocks` record and commit: `T1/FrozenGuestClockTests` proves from
them that every date check holds for 90 minutes after that instant. With the names above nothing else has to change;
another name goes into the runner's `$Guests` table and into `vmPools` as well.

**9b. The first live run**, which is also the proof: `pwsh -File Testbed/host/Invoke-LiveTierOnGuest.ps1 -VMName
<guest>` (section 4c).

**9c. The clone**: `pwsh -File Testbed/host/New-TestbedClone.ps1 -Source <guest> -Name <OutlookAI-Indexed3 or
OutlookAI-Unindexed3> -Execute`. It copies the guest at the checkpoint of its `frozenClocks` record, under the same
name, and sets what a clone needs. Nothing has to be done in it. One live run on it by name is its proof.

**9d. The Office LTSC 2021 state**, `CP-18B-OFFICE2021` on `OutlookAI-Unindexed3`: runbook section 4.7a.

**10. Manifests and logs out**: `pwsh -File Testbed/host/Copy-FromGuest.ps1 -VMName <guest>` (section 3). No live run
needs them, but only its manifest can take a corpus out of a store again.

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
- **The count of processors in use and the idle saver leave it out** (section 5b) until it is in a pool. While it
  runs, lease a free machine of the same size by hand, do not start that one, and save the new one yourself.

After step 9a, in a clone of its own: put the name into its pool in `host/TestbedPool.ps1` in the place of the machine
you lease for it, so that its processors are not counted twice, put its frozen instant into `frozenClocks` as step 9a
says, commit, and run the runner from there with `-VMName <new name>`.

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
it, and deletes the answer disc. Without `-Execute` the second and the third only say what they would do.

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

**Read `C:\Windows\Setup\first-logon.log` on the guest before trusting it.** The script logs what it set and reads every
setting back; compare it with the table in `MEDIA.md`. It runs only where the account is `vmadmin` and the computer name
begins with `OAI-`, and looks at that before it opens its log: **a guest without that log is one where it refused**. Run it
there by hand to read why. `New-AnswerFile.ps1` makes the computer name from the VM's, `OAI-INDEXED` from
`OutlookAI-Indexed`, and refuses one without `OAI-` in front; `-ComputerName` gives another, of 15 characters at most.

**No Windows 11 requirement is bypassed.** There is no `LabConfig`, `BypassTPMCheck`, `BypassSecureBootCheck` or
`BypassRAMCheck` anywhere. A Generation 2 VM with a virtual TPM and Secure Boot meets the requirements, and a guest without
those checks is not the machine people use.

**What `New-AnswerFile.ps1` needs**: the credential file of section 4, and something to build a disc image with. It takes
`oscdimg.exe` from the Windows ADK's Deployment Tools when that is there, and otherwise the IMAPI2FS COM object that comes with
Windows. When neither works it says what is missing and writes nothing, because a broken answer disc looks exactly like an
ordinary Windows setup that asks questions.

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

The suite without the live tests, and every script's `-SelfTest`, run on this machine and nowhere else, through
`host/Invoke-TestsOnBuildVm.ps1`. It holds Windows, the .NET SDK and the NuGet packages of a commit: no Office, no mailbox and
no network. Its computer name is `OAI-BUILD`, and its record is `testbed.json`'s `buildVm`. How it is built from nothing is at
the end of this section.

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
| 1 | a test or a self-test failed, in the suite or in the second time zone; a suite hung; or the filter selected nothing |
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
Windows Search: a real mailbox, production but of lower value than the maintainer's others, which every test only
reads (Q108), and his dedicated test account, the one mailbox the tests write in (Q137, §4e). No PST, no mail sink, no
generated population. It runs the live tests that need an Exchange profile - `Requires=CachedExchange`, with every
other test whose capabilities it has; `Requires=DelegateStore` in a second Outlook profile, where the test account's
mailbox is somebody else's (§4e). Neither address is written in this repository (Q189): `testbed.json` names each
mailbox by its role and the scripts read the address at run time from its credential file.

**The one test machine with internet** - Hyper-V's Default Switch NAT - by the maintainer's exception to the
Dependencies rule (Q111, `AGENTS.md`), because its mailboxes live in his Microsoft 365 tenant. It is connected only
after Windows and Office are in, so both are the other guests' offline install.

Its record is `testbed.json`'s `exchangeVm` block and `liveTestSettings.OutlookAI-Exchange` section. How the machine
that stands today came about, detours included, is the runbook's §4.4, §4.4a and §4.23. **What follows is the way to
build one from an empty disk**, and to build it again when Office's licence runs out (runbook §4.4a, "When Office's
licence runs out").

### What this repository cannot hold

| What | Where it lives | How to get it again |
| --- | --- | --- |
| Windows, Office, the .NET SDK, the VSTO runtime | `.work\media\`, gitignored | `MEDIA.md`: address, version, size and hash of each |
| The guest account's name and password | `live-fixtures\vm-credentials.json`, gitignored | choose them (§4). Any password does: only this machine's Windows knows it |
| The real mailbox | the maintainer's Microsoft 365 tenant, and `live-fixtures\exchange-credentials.json`, gitignored: its address, its password and the secret of its authenticator | any Exchange Online mailbox will do: no test needs a certain mail in it, and none writes in it |
| The test account | the same tenant, and `live-fixtures\exchange-credentials-ai-test.json`, gitignored: the same three | a user of the tenant whose licence includes an Exchange Online mailbox. **No mail has to be put in it**: every test makes its own and takes it away again, and the run for a shared mailbox puts its eight mails there itself (runbook §4.21) |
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
Checkpoint-VM -Name $vm -SnapshotName CP-02-OFFICE-INSTALLED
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
- When the start of Outlook says `FAILED: OUTLOOK.EXE is not running`, Outlook crashed. That happened once, on 2026-12-31,
  in a start without the right order, and in no start after it. Start it again: it then asks whether to start in safe
  mode, and waits. In a second window with the setup above,
  `Invoke-OnGuestDesktop "& 'C:\OutlookAI-Q5\Connect-ExchangeAccount.ps1' -Step Choose -ControlName No"` answers that.

```powershell
Testbed/host/Invoke-ExchangeSignIn.ps1 -VMName $vm -RepoRoot $signIns -Mode NewProfile -StartOutlook
Testbed/host/Invoke-ExchangeSignIn.ps1 -VMName $vm -RepoRoot $signIns -Mode AddAccount -Account hub
Testbed/host/Restart-Guest.ps1 -VMName $vm -RepoRoot $signIns -Execute
Invoke-OnGuest "& 'C:\OutlookAI-Q5\Set-OutlookStoreOrder.ps1' -Execute"                                          # STORE-ORDER-RIGHT
Invoke-OnGuest "& 'C:\OutlookAI-Q5\Start-OutlookUnelevated.ps1' -Profile Outlook -MinUptimeSeconds 240"
Testbed/host/Invoke-ExchangeSignIn.ps1 -VMName $vm -RepoRoot $signIns -Mode Preflight                    # both SIGNED-IN
Invoke-OnGuestDesktop "& 'C:\OutlookAI-Q5\Set-OutlookIndexingDisabled.ps1' -Verify -SettleMinutes 1 -WaitMinutes 10 -MinimumOutlookRows 1"   # INDEXED
Checkpoint-VM -Name $vm -SnapshotName CP-03-EXCHANGE-SIGNED-IN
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
Checkpoint-VM -Name $vm -SnapshotName CP-08-ADDIN-READY
```

**E6. Windows' updates, the suite, and the checkpoint the runner restores.** One run does the rest: it stages the commit,
installs the SDK, updates Windows to the end and holds it at 25H2, pauses the updates again, has both mailboxes come down
anew, reads Office's licence and runs the tests that write nothing. When they are green it takes the checkpoint and rests
on it. It takes the lease itself, so give yours back first.

```powershell
Testbed/host/Set-TestbedLease.ps1 -VMName $vm -Release -Reason 'building the Exchange machine'
pwsh -File Testbed/host/Invoke-LiveTierOnGuest.ps1 -VMName OutlookAI-Exchange -RepoRoot $signIns -Checkpoint CP-08-ADDIN-READY -RestingCheckpoint CP-08-ADDIN-READY -UpdateWindows -GreenCheckpoint CP-12-WINDOWS-UPDATED -RestOnGreen -FilterSuffix '&Writes=Nothing'
```

**E7. The proof that it writes too**: `pwsh -File Testbed/host/Invoke-LiveTierOnGuest.ps1 -VMName OutlookAI-Exchange -RepoRoot $signIns`, §4e's
whole run, or a few of its tests with `-FilterSuffix '&FullyQualifiedName~LiveDraftTests'`.

**The names.** The checkpoints have the names of `testbed.json`'s list, so on a new host nothing in the repository
changes: the runner restores `CP-12-WINDOWS-UPDATED`. On a host that still has the older machine a checkpoint needs a name
of its own - a letter behind the number, `CP-02B-OFFICE-INSTALLED` - and the last one's name then goes into
`testbed.json` (`exchangeVm.checkpoints`, as the last), into `Invoke-LiveTierOnGuest.ps1` (the machine's `Checkpoint`, and
its self-test) and into the runbook's §2.11. The machine is built anew inside itself: restore the checkpoint of E2 and go
on at E3.

**What the build changes, and where.** On the machine: all of the above, and a checkpoint takes it back. In the two
mailboxes: no mail, contact or appointment; Outlook makes the folders and settings of its own that it makes in every
mailbox it opens. In the tenant: two sign-ins in its log, and no device. The runs of E6 and E7 write in the test account
alone, and take back what they wrote.

**The mailboxes on the PC.** A run needs both accounts connected, and each mailbox in the index once, with rows; the
runner sets the test account to keep all its mail and waits for the rest. Both mailboxes are small, and a run that starts
from a checkpoint has their copies made anew: in the two runs of 2026-12-16 and 2026-12-30 both stood in the index at the
first look, five to seven minutes after the restore, of which four are the wait for Windows after its restart.

**A new host** has no list of earlier runs. Nothing can go wrong by that: a run takes away only what a run on the list
made, so when the test account holds a test mail of a run that is not on it, the run refuses before it starts, with
`TAGGED ITEM OF NO RECORDED RUN IN THE HUB`, and deletes nothing. The mail's own subject names its run, behind
`[OutlookAI-McpTest]`: `oair` and fourteen digits. Put that name on the list and the next run takes the mail away:
`Add-Content C:\OutlookAI-Testbed\exchange-runs\ledger.jsonl '{"marker":"oair<the digits>","event":"started"}'`.

### The sign-in, and what the machine taught

**The sign-in, and where the secrets go.** Each account's credential is its own gitignored file in
`live-fixtures/` (§4) - `exchange-credentials.json` for the real mailbox, password and TOTP;
`exchange-credentials-ai-test.json` for the test account, password and TOTP - read only by
`host/Get-ExchangeCredential.ps1 -Account <address>`, in memory, on the host, at the moment each secret
is typed; `host/Invoke-ExchangeSignIn.ps1` types a password only for an account `testbed.json`'s
`exchangeVm.accounts` records, given by role (`-Account hub`, `-Account bystander`) or address. Each
file's `account` field is also where the address itself comes from: `testbed.json` holds none
(Q189). After the password it READS the next page before it types anything
(`guest/Connect-ExchangeAccount.ps1 -Step Page`): a code page is answered only for an account with a
TOTP secret, and any other second-factor page - "More information required" (MFA registration),
"Approve sign in request", "Verify your identity" - stops the sign-in with exit 5 and the page's own
words, for the maintainer; nothing is clicked on his behalf, "Skip for now" included. The guest never receives one as data: the
host types it through Hyper-V's synthetic keyboard (`Msvm_Keyboard.TypeText`), so no script, task
definition, job directory or pipe in the guest ever holds it, and the guest's one copy is the token
cache Windows keeps for Outlook. Keystrokes go wherever the focus is, so the guest half,
`guest/Connect-ExchangeAccount.ps1`, finds the page, puts the focus on the one field, reads it back -
a password field for the password - and HOLDS it while the host types; anything else - `LOST-FOCUS`,
`NOT-FOUND`, a timeout - stops the run with nothing typed. It answers the device-registration offer
with "No, this app only", never "Yes", which would add a device to his tenant.

**A checkpoint undoes nothing on the server.** Every change to the mailbox is permanent at Microsoft:
restoring a checkpoint only makes the cached copy resync. **A restore outside the runner must also set
both .ost files aside** (`guest/Reset-OutlookOfflineStore.ps1 -Execute -ResetSearchIndex`, once
`host/Restart-Guest.ps1` has quit Outlook), or go through the runner's `-Checkpoint` path, which does:
a restored .ost is older than the server, and Outlook refuses it. It then holds that mailbox
disconnected, with no sign-in for `-Mode Reauth` to answer; `-Mode Preflight` says `OLD-OST` for it
(2026-11-18: a restore after a write run left the bystander disconnected for hours). And a sign-in token inside a checkpoint may
have expired or been rotated since: `guest/Connect-ExchangeAccount.ps1 -Step Verify -Account <address>`
says `SIGNED-IN` or `NOT-SIGNED-IN`, and `host/Invoke-ExchangeSignIn.ps1 -Mode Reauth` answers the
sign-in Outlook raises. Measured 2026-10-03: `CP-04`, restored ten minutes after it was taken, read `SIGNED-IN`; how long a token inside a checkpoint stays good is not measured yet.

**Eight things this VM found about the guests' Windows**, worth knowing on any of them (5 and 6 on
2026-10-08, 7 on 2026-11-17, 8 on 2026-12-28):

1. **Windows Terminal is the default console host on this build, and it ignores `-WindowStyle
   Hidden`.** Every `guest/Register-InteractiveTask.ps1` job showed a visible terminal window and
   took the keyboard focus while it ran. `host/Invoke-ExchangeSignIn.ps1` sets the documented per-user
   choice back to the Windows Console Host first (`HKCU:\Console\%%Startup`, `DelegationConsole` and
   `DelegationTerminal`), which honours it.
2. **The Start menu can be open at first logon, holding the focus**, and `SetForegroundWindow` alone
   does not take it back. The guest half presses Escape only when the foreground belongs to the
   shell's Start or search host, and takes the foreground by attaching to the holder's input.
3. **Two PowerShell Direct connections opened at once fail as a bad credential** - "The credential
   is invalid" - and each counts as a failed logon, against Windows 11's default lockout of 10 in 10
   minutes (five were counted in one afternoon). `Open-TestbedSession` (`host/TestbedPool.ps1`), through
   which every host script opens its session, tries a refused password twice more, 30 s apart, and then
   stops (2026-12-28). A host script that needs a second channel into the
   guest opens one session and runs the second thing as a job inside the guest.
4. **Outlook's Object Model Guard comes back whenever Defender's signatures go stale - online or not.**
   The image's signatures were a year old; Windows Update had not replaced them in the VM's first
   hour, and after a checkpoint restore Security Center reported them out of date: the next run's
   census met an Allow/Deny prompt on its first address read, and six stacked prompts later the run
   had refused on a 300-second timeout, twice. `Update-MpSignature` cleared it in 26 s.
   `host/Invoke-ExchangeSignIn.ps1 -Mode Preflight` does that before every run and waits for Security
   Center to agree. Q80's auto-approve policy, which removes the dependency, is NOT applied here: it is
   the offline guests' answer, and widening it is the maintainer's decision (`TODO.md`).
5. **Outlook's start-up "Check out our new look" theme dialog blocks Quit() and the index.** Measured
   2026-10-08, at the first Outlook start after the test account was added: an owned NetUI dialog
   ("Choose a theme for your Microsoft 365 apps", Office Theme, OK) sat over the explorer. Until it was
   answered OK - which keeps the current theme - Outlook never registered the new mailbox with Windows
   Search, and a Quit() from `host/Restart-Guest.ps1` returned without Outlook exiting, a WM_CLOSE on its
   window too, for half an hour. Its dialog check looked only at `#32770` windows; since 2026-10-08 it
   refuses a visible `NUIDialog` as well, so the next one is named instead of parking a restart. The settings
   of E2 keep it away: the machine built on 2026-12-31 never showed it.
6. **Exchange automaps the test account into the real mailbox's.** After the restart a THIRD store
   appeared, named by the test account's display name, `ExchangeStoreType` 1, online - the test
   account's mailbox once more, as a delegate store under the real mailbox's account, which therefore
   holds Full Access to it. On a new machine it comes before the test account itself is added (2026-12-31). It then
   stands first, Outlook takes it for that account's own mailbox, and the sign-in check says `NOT-SIGNED-IN`: E4 puts it
   last with `guest/Set-OutlookStoreOrder.ps1`. It is the
   maintainer's tenant setting, not the VM's, and it stays (runbook section 4.4a). The settings leave it undeclared: it IS the hub,
   so a census of it would read the hub's own churn as a loss, and the write guards refuse it by name.
   Measured 2026-11-17: its `PR_STORE_RECORD_KEY` and the mailbox DN in its StoreID equal the test
   account's own store's, and differ from the real mailbox's. Since then the tripwire proves it by
   identity
   before every baseline (`T2/LiveMailboxIdentity.cs`): the hub's name must be the store the test
   account delivers to, not a delegate entry; an entry with the hub's record key may be neither watched
   nor declared a bystander; and no two watched stores may be one mailbox - or the tier refuses.
7. **Past Office's activation grace, and right after a boot (2026-11-17, after 40 days saved).** Every
   start of Outlook with a window raised Office's modal Activation Wizard before the Explorer window, and
   the Explorer waited for it: `guest/Start-OutlookUnelevated.ps1` closes it with its own Close button and
   says so, and the runner's summary records the count (`Testbed/MEDIA.md`, "The licence
   clocks"). And an Outlook started 38 s and 79 s after a boot met the Object Model Guard prompt on its
   first out-of-process address read although Defender read up to date before the start; started 2 min
   and 8 min after a boot it did not - so the runner starts Outlook here no sooner than 240 s after the
   boot (`-MinUptimeSeconds 240`), with Defender's preflight first. The maintainer keeps that preflight
   as the only remedy, no auto-approve policy (Q139 (a), 2026-10-11).
8. **Look at the network first: after a restart of the host the VM can wake without one.** Hyper-V's
   Default Switch takes another range of addresses when the host restarts, and a VM saved across the
   restart wakes with its old address, which leads nowhere. Outlook then holds both accounts disconnected
   (`ExchangeConnectionMode` 400) and shows no sign-in page: it reads as a lapsed sign-in and is none.
   Found 2026-12-28, two days after a restart of the host: the address was that of 2026-12-16. `ipconfig
   /renew`, and `/release` before it, got no answer in two minutes; `Restart-NetAdapter -Name Ethernet`
   on the guest had a new address in 6 s, and both accounts were connected at the next look with nothing
   typed. Since then `host/Invoke-ExchangeSignIn.ps1` looks at the network before anything else, in every
   mode, the preflight of a live run included: when the guest does not reach Microsoft 365 it restarts the
   adapter once, and when that does not help it says `NO NETWORK` and ends. PowerShell Direct does not use
   the guest's network, so the restart cuts nothing off.

---

## 2. Two facts that govern everything else

**A guest compiles one thing, the live suite, and has no network to fetch anything with.** The suite is built there,
offline, with the .NET SDK that `guest/Install-DotnetSdk.ps1` installs, from the source and the packages that
`host/Publish-LiveTierPayload.ps1` stages. The server and the tools the other scripts drive are published on the host by
`host/Publish-GuestPayload.ps1` and copied in, which is why the guest's working directory holds `McpServer.zip` and
`Tools.zip`.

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
  the corpus tag. So copy it off the guest after every build, with `host/Copy-FromGuest.ps1`.

### What gates a build

`guest/Build-Corpus.ps1 -Execute` runs the plan, its own checks, `corpus-probe`, `corpus-build` and
`corpus-census`, and stops at the first that fails:

- **The profile has no mail account, and nothing overrides that.** A build makes unsent items in bulk,
  and an item that ends in the Outbox of a profile with an account is real mail on its way out. Any
  account refuses, not only one that delivers into this store, because every account can send an item
  that lives anywhere.
- **The default profile is that account-less one, Outlook is running and warm, and no `ImportPRF`
  waits** (section 4b-i). The tool logs on with the default profile, and a cold Outlook does not answer
  within its three-minute limit.
- **The store is a local data file** that `-Store` names, by four separate facts read over COM.
- **Placement, and then dates, verify on throwaway items.** The build takes the first way of each that
  works: `PostAsNote` for a store that is not the profile's default (Corpus A),
  `DraftsThenMoveWithSentFlag` for one that is, and `PropertyAccessorDates` for the dates.
- **The census finds the plan**: the right count in the right folders, every item once, nothing left in
  Drafts or the Outbox, no probe item left behind. Its answer decides the build's exit code, because a
  build can report every item created while all of them sit in Drafts.

### When a probe fails

Nothing builds past a failed probe, because such a corpus looks right in Outlook and proves nothing.

- **Placement not achievable.** The items would stay in Drafts, which the product's check for new mail
  does not read, or in a place no person can see. Read `landedIn` under `placement probe` in the output:
  it names the folder each way left its item in. `Drafts` means Outlook still takes the item for unsent. A folder of
  another store means the target is not the profile's default store, where only `PostAsNote` stays in
  the target. `UNPROVEN` is no failure of the store: the folder's table was not read to its end, so run
  the probe again.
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
`host/Copy-FromGuest.ps1` puts every guest's manifest in one folder. With one id on two guests the
second copy would replace the first, and the first corpus could never be removed again. So the ids
differ, by the property in which the guests differ. Neither id contains the other, so that a search for
one never selects the other, and neither has an underscore, which is a wildcard in Outlook's filters.

`Copy-FromGuest.ps1` refuses to replace a file that holds something else, unless `-Force` is given. That
is why the manifests stay in one folder: two corpora with one id collide there, where a person sees it.
Logs are the other case. They are the same kind of file from two machines, so they go to a folder per
guest, `<Destination>\<VMName>\`.

### A stale corpus is built again

The items keep their dates while the clock runs, so some weeks after its anchor a corpus has nothing
left in the narrow windows - and a test that asks for an empty window still passes. `corpus-verify`
opens no Outlook, runs on the host and refuses once that has happened, and the live tier runs the same
check before its first test. On the frozen guests it never happens.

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
- **Every store but the corpus is named as an address under `.invalid`.** The product finds a small store in the index only
  through mail addressed to it, and only for a name that looks like an address.

The hub, the bystander and the identity store are filled by the generator, `corpus-build --population`, in step 8a of
section 1; their ids and seeds are in `testbed.json`, `corpusIdConvention.populations`, and what each holds is in runbook
section 3b.

---

## 4. Credentials

**Never in this repository: it is public, and what was in it once stays in its history.**

| What | Where it lives | How to create it |
| --- | --- | --- |
| Guest account password (PowerShell Direct, autologon) | `McpServer/OutlookAI.McpServer.Tests/live-fixtures/vm-credentials.json`, gitignored | **By hand, once, before the first `host/New-AnswerFile.ps1`**, in the main checkout: `{ "vmName": "", "username": "vmadmin", "password": "<a password you make up>" }`. The answer file makes the account with it, so there is nothing to set on a guest. `vmName` stays empty, because one account serves every machine (section 4a), and the name is `vmadmin`, because every guest script that writes refuses another. `host/Get-GuestCredential.ps1` is the only reader and its banner has the fields that are notes. The password never expires: `guest/Complete-FirstLogon.ps1` sets that at the first logon, and `host/New-AnswerFile.ps1` refuses a volume whose first-logon script does not (runbook section 4.5a) |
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

- **`-VMName`, or `-Name`, is mandatory** in every script under `host/` that acts on one machine. Leave it out and the script
  asks or fails. The two publishing scripts for the guests, `Publish-GuestPayload.ps1` and `Publish-LiveTierPayload.ps1`, take
  none: they only build here, and the copy-in names the machine.
- **The credential's `vmName` is empty**, which means "for any guest". `host/Get-GuestCredential.ps1` refuses a credential whose
  `vmName` names another machine, and with one account for all of them there is no wrong machine to protect.
- **A pool is one machine, copied.** `host/TestbedPool.ps1` lists each source with its copies: `OutlookAI-Build` with
  `OutlookAI-Build2` and `OutlookAI-Build3`, `OutlookAI-Indexed` with `OutlookAI-Indexed3`, `OutlookAI-Unindexed` with
  `OutlookAI-Unindexed3`. To take whichever of a pool is free is no guess. So `host/Invoke-TestsOnBuildVm.ps1` needs no name:
  it takes a build VM, refuses any name outside that pool, and looks at the computer name inside before it copies anything in.
  `host/Invoke-LiveTierOnGuest.ps1` takes `-VMName` or `-Kind`, and refuses neither given. `OutlookAI-Exchange` is in no pool
  and is never copied.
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

`guest/New-OutlookProfile.ps1 -Verify` checks a profile against what its name says it holds.

**Every one of them refuses on the wrong machine**: unless the session is `vmadmin`'s, the guests' autologon account
(section 2), nothing is written. No switch turns that off; `-ExpectedUser <name>` is the one way past it, for a guest with a
second Windows account. The scripts that change Windows itself ask for a computer name with `OAI-` in front as well.
`Tools/Checks/check-testbed-references.ps1` check 9 fails when a guest script that writes does not call its guard, or calls it
after its first write.

**In a self-test, never compare text with `-like`; use `String.Contains`.** PowerShell reads `[...]` in a pattern as a set of
characters: `$prf -like '*[Account1]*'` asks for any one of `A c o u n t 1`, and nearly every text has one. Every section
header of a `.prf` is in brackets, so such a test passes for the wrong reason. It is the trap of mailbox-safety rule 2
(`AGENTS.md`), where the same operator once matched nearly every subject of a real mailbox.

### 4b-i. `ImportPRF` is taken away after the import

`ImportPRF` under `HKCU\...\Outlook\Setup` names a `.prf`, and Outlook reads it at every start. Ours carry
`OverwriteProfile=Yes`, so an import that ran again would make the profile anew, and every store attached since would be out
of it, its file left on the disk. On a guest with a corpus that looks as if the corpus had vanished.

**Outlook takes the value away itself, within about five seconds of the start that reads it.** Three things hold that,
whatever Outlook does: `New-TierProfile.ps1 -Verify` and `New-OutlookProfile.ps1 -Verify` remove a value that is still there
and names their own `.prf`, but only once the import has run, because taking it away earlier cancels the import;
`guest/Build-Corpus.ps1` refuses to build while one is set; and `.\New-OutlookProfile.ps1 -ClearImportPrf -Execute` removes it
by hand.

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
`QueryInterface` answers `E_NOINTERFACE`, which looks like an Office that lacks it. No script deletes a profile.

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
fetch, rest, report. On every path it puts the resting checkpoint back, saves the guest and gives the lease up.

| Exit code | What it says |
| --- | --- |
| 0 | every test passed, and every proof of the suite's own |
| 1 | a test failed, a proof failed, Outlook crashed, or the filter selected nothing. The proofs are the sweep for items a test left and the count of every mailbox before and after |
| 2 | the commit did not build, or was not ready on the guest |
| 3 | nothing was tested: the gate, the lease, the VM or a time limit |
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
- **`-SearchServiceRequests`** lets a live test put Windows Search into a state on purpose: stop or end the service, throw the
  index away, freeze or end the processes that read mail for it, fill the disk. The suite itself runs not elevated and may do
  none of that, so `guest/Serve-SearchServiceRequests.ps1` does it on request.
- **`-SearchRepairs`** is that and `guest/Set-SearchRepairTestState.ps1`, for `T2/LiveSearchRepairTests`, which break the
  search, repair it through `fix_search` and hold that it answers again. Select those tests alone, because beside others they
  write NOT RUN. Windows' question for administrator rights is answered with yes by a setting there, because nobody at a guest
  can answer it; one test has Windows ask and leaves the question unanswered, so a person's yes is the one step no run shows.
- **`-Checkpoint`** starts from another checkpoint. From one whose clock is not frozen the run restarts the guest and builds
  the hub again first (step 9a).

Everything an option changes on a guest goes with the restore at the end. So all but `-Kind` and `-Checkpoint` run from a
frozen checkpoint only, and never on the Exchange VM.

**The guests' clocks stand still.** Every run restores the checkpoint that `testbed.json`'s `frozenClocks` names,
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

The runner does all of this. By hand, in this order: restore the frozen checkpoint, stage the commit, run
`host/Set-GuestClockFrozen.ps1 -VMName <guest> -Verify`, start Outlook NOT elevated on the tier profile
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

Its filter is `Category=Live&Requires!=LocalSignatures&Requires!=DelegateStore&Requires!=GeneratedPopulation&Requires!=IdentityAccount&Requires!=ProbePopulation&Requires!=PstStore&Requires!=SharedMailbox`
(`LiveRunFilters.ExchangeTestAccount`, pinned by `T1/LiveTierInventoryTests`): the broadest the VM can
honestly run - every live test, read and write, except those that write a signature or touch an
account's default one (`LocalSignatures`: this Office roams signatures wherever the testbed's
connected-experience policies are not set, measured 2026-11-18, runbook §4.4a, and no sweep would remove
one from the mailbox - and the test-side MCP client refuses `manage_signature` here outright), a delegate store (which this profile has none of: they run in the second one, below), the PST guests'
generated population or their curated probe population (the test account holds neither), an identity
account (the other mailbox is a bystander) or a data file - and never the one-off removal of the
bystander's confirmed leftover (`ConfirmedLeftover`, Q138), which runs only when named, below. The
add-in's tests run: it is installed (§1d, E5). Before the baseline census the tripwire proves the hub's name is the test account's own store
and that the automapped online entry of the same mailbox is neither watched nor a bystander
(`T2/LiveMailboxIdentity.cs`). The runbook's §4.4a records what it found.

**What it runs.** Its filter is
`Category=Live&Requires!=LocalSignatures&Requires!=DelegateStore&Requires!=GeneratedPopulation&Requires!=IdentityAccount&Requires!=ProbePopulation&Requires!=PstStore&Requires!=ConfirmedLeftover&Requires!=SharedMailbox`
(`LiveRunFilters.ExchangeTestAccount`): every live test, read and write, except what the VM cannot do. It leaves out the tests
that write a signature, because Office can copy one into the mailbox, where no sweep finds it; those of somebody else's
mailbox, which have runs of their own below; and those that need the Outlook guests' made-up data, an identity account or a
data file. Once Office's days are over, Outlook creates no item, and the runner keeps to the tests that write nothing:
`Category=Live&Requires!=LocalSignatures&Requires!=DelegateStore&Requires!=GeneratedPopulation&Requires!=IdentityAccount&Requires!=ProbePopulation&Requires!=PstStore&Requires!=ConfirmedLeftover&Requires!=SharedMailbox&Writes=Nothing`.
Its first line then says NARROWED BY OFFICE'S LICENCE. How those days start again: runbook section 4.4a.

**The other runs there**, where `<name>` is the newest checkpoint, the last of `testbed.json`'s `exchangeVm.checkpoints`:

**Office's licence, and the write tests.** Office on the VM is never activated, and past its 30 days Outlook
there creates no item through its object model, so every test that seeds a mail or makes a draft fails at its
first item. Where those days stand, how they start again, and what to do when they no longer can: runbook §4.4a,
"When Office's licence runs out".
**The runner reads the licence on every run** (220 (a)), after the preflight, with the query of
`MEDIA.md`: the summary's `licence` line gives the days left, the day the grace ends and the re-arms
left, and summary.json's `officeLicence` the same. Past the grace a run keeps to the tests that write
nothing - its filter with `&Writes=Nothing`, for the derived one
`Category=Live&Requires!=LocalSignatures&Requires!=DelegateStore&Requires!=GeneratedPopulation&Requires!=IdentityAccount&Requires!=ProbePopulation&Requires!=PstStore&Requires!=SharedMailbox&Writes=Nothing`
(`LiveRunFilters.ExchangeTestAccountWritesNothing`) - and its first line says NARROWED BY OFFICE'S
LICENCE. A licence it could not read - no row, as while the licensing service starts - leaves the filter
as it is, and the line says NOT READ.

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
| `testbed.json` | The machines' parameters, which the scripts and tests read: the corpus and population ids with their seeds (section 3), the build VM, the pools, the frozen clocks, the Exchange VM, and each guest's live-test settings values |
| `live-test-settings.example.json` | Complete example of the gitignored settings file, every field present, placeholders only - the watched and the indexed list, the probe term and the subject-only probe as a test guest carries them, and (2026-09-24) `hubPopulationManifestPath`, the manifest of the hub's generated population that `guest/Reset-HubPopulation.ps1` rebuilds from and the frontier test reads - a test guest's field only; the maintainer's own file leaves it out. Every address in it is under `.invalid`, and `Tools/Checks/check-testbed-references.ps1` check 8 fails the build if one ever is not. |
| `live-test-settings.template.json` | The same shape as the example, holding **tokens only**: every value is a double-brace token spelling its own JSON path in a guest's `liveTestSettings` section. `Tools/Checks/check-testbed-references.ps1` check 8 fails the build if its fields stop matching the example's or a value in it stops being a token, and `T1/LiveTestSettingsTemplateTests` renders it with synthetic values through the live tier's own loader. |
| `live-test-settings.synthetic.json` | A synthetic four-store indexed guest's values, in the shape of a guest's `liveTestSettings` section of `testbed.json`: `.invalid` addresses and made-up store names only. `T1/LiveTestSettingsTemplateTests` and `host/New-LiveTestSettings.ps1`'s `-SelfTest` both render the template with it, one copy for both (2026-11-20, the code-sharing survey's T16), and `Tools/Checks/check-testbed-references.ps1` check 8 fails the build if its fields stop matching the template's or an address in it stops ending in `.invalid`. |
| `host/New-LiveTestSettings.ps1` | Renders one guest's gitignored `live-test-settings.json` from that template and the guest's section of `testbed.json`, into `.work/`. `-VMName` is mandatory (§4a). **Refuses** while any value is still a placeholder (naming each), anything the tier would refuse at start, and the documented rules the tier does not itself enforce - a bystander must also be in `expectedStoreDisplayNames`, the corpus store must be a bystander, the hub must be shaped as an address; on the indexed guest the indexed list must run hub, bystander, corpus, with every entry but the corpus named as an address, and carry the generator's probe term and a complete subject-only probe on the hub; on the unindexed guest the indexed list, the probe term and the probe block must be empty or absent; every address must be under `.invalid`; a corpus below the size `corpusIdConvention` requires is refused; and (2026-09-24) every guest must name its hub population's manifest, `hubPopulationManifestPath`, as an absolute `corpus-<id>.jsonl` for the ONE hub id `corpusIdConvention.populations` assigns that guest - never the measurement corpus's manifest. **Never writes into a `live-fixtures` directory on the host**, however the path is spelled - checked first, on the resolved path and again on the path Windows reports - and inside a git working tree only under `.work/`. Prints the `Copy-ToGuest.ps1` line for the guest's destination, and what it could not check: that the guest's tier profile actually mounts every store it names. **Has rendered a real guest's file: `OutlookAI-Unindexed`'s**, first on 2026-09-24 from that guest's section, filled with the store names read over COM in its tier profile - rendered and admitted, the same SHA-256 on host and guest (runbook §4.1 step 8, `CP-13-LIVE-SETTINGS`) - and again for §4.1a on 2026-09-27, and for §4.1d on 2026-10-03 (`CP-12B-POPULATIONS-V2`). **And `OutlookAI-Indexed`'s, 2026-10-03** (§4.2c, `CP-16C-POPULATIONS-V2`), read in its tier profile the same morning - with no corpus block: the tier profile did not mount Corpus A then - **and again that morning with its 160,000-item corpus declared** (§4.2d, `CP-17C-CORPUS-160K`): the first corpus block the renderer has admitted for a real guest, at the minimum it holds that guest to. (Corrected 2026-09-27; it said "Never rendered a real guest's file", written five hours before the first one.) `-SelfTest` is 179 assertions over its decisions, 0 failures, under Windows PowerShell 5.1 and PowerShell 7 (2026-09-24). `-SharedMailboxName` renders the Exchange VM's second Outlook profile instead: the real mailbox's account alone, read-only, and the named mailbox its one delegate (2026-12-28, runbook §4.21). |
| `guest/autounattend.template.xml` | The unattended-install answer file. Locale, disk layout, local account, autologon - and placeholder tokens where the password goes. Contains no credential and must never contain one. |
| `host/New-AnswerFile.ps1` | Fills that template from the gitignored credential and packages it as a small ISO. **Refuses a volume whose first-logon script does not set the account's password never to expire** (2026-11-17, read from the script's syntax tree), and `-SelfTest` pins that and its other checks on the committed template and script. Writes into gitignored scratch only, and refuses anywhere else. `-VMName` is mandatory (§4a). The ISO holds the guest password in clear text; step 3a deletes it once setup has consumed it. **Refuses to replace an ISO already at its output path** unless `-Replace` (2026-09-24): on this route one survives only an unfinished build or a guest whose checkpoints reference it - both current guests' do (§1b) - and replacing deletes the old file first. That refusal was run on the workstation against a stand-in file: it refused before reading the credential or writing anything. |
| `guest/Complete-FirstLogon.ps1` | The first-logon fix-ups the answer file cannot express: the en-NL language list, the home location, the locales, the account's password never expiring (2026-11-17; section 4), no weekly defragmentation, no sleep, no fast startup. Logs and reads back everything it set. **Guarded since 2026-09-24** by a restated two-axis guard - `vmadmin` AND a computer name starting `OAI-`, the answer file's own convention - because the answer volume carries it alone; it refuses before opening its log, so a refusal leaves a guest with no `first-logon.log` at all. Refusal proven on the workstation (no arguments and `-SkipPower`: nothing written, every setting it names unchanged); its guard's inputs were measured at a real first logon on 2026-09-15 (`on OAI-UNINDEXED as vmadmin`), but the guarded script has not yet run at one. |
| `host/New-TestbedVm.ps1` | Creates the Hyper-V guest, attaches the Windows ISO and the answer volume, boots it, and records the spec it chose. `-Name` is mandatory (§4a). **`-CompleteInstall`** (step 3a, 2026-09-24) finishes it: waits for the first-logon log's DONE line, ejects both discs, takes `CP-01-WIN-CLEAN` with no disc in it, and deletes the answer ISO once no VM or checkpoint on the host references it; it refuses on a guest whose `CP-01-WIN-CLEAN` already holds a disc - both current guests - changing nothing. **First run 2026-10-03, building `OutlookAI-Build` (§1c), and it refused twice, safely, before it finished:** the first-logon wait read the log's DONE line, but the eject read-back went through a VM object fetched before the eject and still listed both ISOs, and the checkpoint read-back straight after `Checkpoint-VM` listed none. Both now read by name and poll (30 s, 60 s); re-run, it went straight to the answer ISO and deleted it. `-StaticMemory` since the same day: `New-VM` here leaves dynamic memory on with a 1 TB ceiling, and the spec file now records the memory the VM actually got. `-SelfTest` covers its decisions, 28 assertions in both shells. |
| `host/Publish-GuestPayload.ps1` | Publishes the MCP server and the remediation tools on the host and zips them for copy-in. Host-only, so it takes no VM name; one payload serves both Outlook guests. `-Only` takes one of the two, and `-Framework` another target framework, for a released version (`host/Invoke-LiveTierOnGuest.ps1 -ReleasedServer`, 2026-12-21). |
| `host/Get-GuestCredential.ps1` | Loads the guest credential from the gitignored fixtures directory. Documents the one place a credential may live; contains none. `-VMName` is mandatory (§4a). |
| `host/OwnEditionModules.ps1` | **Not run on its own: dot-sourced** near the top of every host script that uses a Security or Utility cmdlet - `Get-GuestCredential.ps1` (and so every script that fetches a credential through it), `Copy-FromGuest.ps1`, `Get-TestbedMedia.ps1`, `New-LiveTestSettings.ps1`, `Publish-AddInPayload.ps1`, `Publish-LiveTierPayload.ps1`. Imports the running PowerShell's OWN copies of those two modules by path. Windows PowerShell 5.1 started by `Start-Process` from PowerShell 7 inherits 7's module path and cannot use 7's copies - no `ConvertTo-SecureString`, no `Get-FileHash`, no `Cert:` drive - measured 2026-09-27; everywhere else the import changes nothing. |
| `host/Copy-ToGuest.ps1` | Copies a file or a zip into the guest over PowerShell Direct. `-VMName` is mandatory (§4a). `-Session` takes a session the caller has open there, and leaves it open. |
| `host/Copy-FromGuest.ps1` | Gets results, logs and the corpus manifest back out. `-VMName` is mandatory (§4a), and it also names the subdirectory results land in. **The manifest goes to the shared root** - safe because each guest has its own corpus id, and kept there so a reused id still collides visibly; **`measure.jsonl` and the logs go to `<Destination>\<VMName>\`**, because what differs about a transcript is the machine that produced it (§3). It refuses to replace any pulled file whose content differs, unless `-Force` says you mean it. |
| `guest/Register-InteractiveTask.ps1` | The session-1 scheduled-task recipe. Everything COM-touching goes through it. **Guarded since 2026-09-24** (`Assert-TestbedGuest`, so `guest/OutlookMapiInterop.ps1` must sit beside it - §1 step 4a - and since 2026-11-20 `guest/ScriptHelpers.ps1` too, for the token read): on the workstation it refused before creating a job directory or touching a task; for `vmadmin` on a guest the guard returns silently - **run on `OAI-UNINDEXED` 2026-09-24, three jobs.** **`-RunLevel Highest|Limited` since the same day**: Highest, ELEVATED, stays the default - every caller before it expects it, and the installers refuse without it; Limited, NOT elevated, is what the live tier runs at (§4c says why: an elevated Outlook never feeds the index, and COM does not attach across integrity levels). A Limited job whose token is elevated anyway refuses before any of its work runs (exit 4), and an `OUTLOOK.EXE` already running at the other level is named in a warning. Measured there: the default gave the job `High Mandatory Level`, Limited gave `Medium`, and a Limited job's own script re-run from an elevated shell refused with exit 4. **An inline `-Script` runs as its own `work.ps1` since 2026-09-27 (Q91)**, so its `exit N` reaches `exit.txt` - pasted into the wrapper, as before, it recorded 0 - and a body that does not parse fails at once with exit 1 instead of leaving no `exit.txt`; `-ScriptPath` is unchanged, byte for byte. Proven on the host under both PowerShells, and by every live run on the guests (`Docs/live-tier-on-the-vm.md` section 8 item 10). **Its wait for `exit.txt` runs on a stopwatch since 2026-11-18**: on a frozen guest a wall-clock deadline twice ended it while the work still ran (`Docs/live-tier-on-the-vm.md` section 4.5). |
| `host/Set-GuestClockFrozen.ps1` | **The frozen clock of the two Outlook guests (Q130 (a), decided 2026-10-03).** `-Verify` (the default, read-only) is the guard a live run calls after its restore and staging, right before the suite: time sync OFF, the guest restored from the frozen checkpoint `testbed.json`'s `frozenClocks` records, and its clock - read over PowerShell Direct - no more than 2 minutes before the frozen instant and no more than the record's `suiteStartWithinMinutes` after it; exit 0 `FROZEN`, 1 `NOT-FROZEN` or `CLOCK-MOVED`, 3 cannot tell, 4 refused. `-FromCheckpoint <running checkpoint> -NewCheckpoint <name> -Execute` makes a frozen checkpoint: saves the VM, restores the base (Saved), turns time sync off while it is saved, starts it - it resumes at the base's own instant - checks the clock holds its offset for 20 s, takes the checkpoint between two clock readings, proves it by a restore, and leaves the VM saved on it; it never deletes or overwrites a checkpoint and never restarts the guest. Refuses the build VM (its runner needs the host's clock) and `OutlookAI-Exchange` (Microsoft 365 needs real time) by name. Runbook §4.5 is the record |
| `host/Restart-Guest.ps1` | **The way to restart a guest - the only one.** The restarts on record before 2026-09-24 were mostly `shutdown /r /t 5` (or 10, 15, 20), and Microsoft documents that a timeout above 0 implies `/f`: each of those FORCE-CLOSED whatever Outlook was still running, PSTs open. This one quits Outlook first, the way mailbox-safety rule 7 says, in session 1 at Outlook's OWN integrity level (it reads the process token - an elevated caller cannot see a non-elevated Outlook in the Running Object Table, nor the reverse): attaches to the RUNNING instance - through the Running Object Table first, and after 20 s through the running instance's class object, the way the product's own server attaches, because Office joins the Running Object Table only once its window loses focus and on an unattended guest nothing takes it (KB 238610, and measured: a minute of `MK_E_UNAVAILABLE` from an Outlook nine minutes up); refuses on any visible Outlook dialog, an open Inspector, a non-empty Outbox in any store, the installer mutex or a known COM client (`OutlookAI.McpServer`, `OutlookAI.RemediationTools`, `testhost`); releases every COM reference before `Quit()`; and waits for OUTLOOK.EXE to leave, never killing it. Then `shutdown.exe /r /t 0` with no `/f`, and it waits for the heartbeat to drop and return, a LATER boot time (proof a restart happened) and the console session Active. `-CancelLogonPrompt` presses Cancel on the tier profile's POP3 "Internet Email - tier" logon prompt, which that profile raises at every start; nothing else is ever clicked, and a security prompt is always a refusal. Dry run without `-Execute`. **RUN 2026-09-24 on `OutlookAI-Indexed` 18 times - 3 with an elevated Outlook up, 15 with a non-elevated one: 16 restarts, Outlook gone by the first check after `Quit()` every time and the console Active again 19 to 47 s after the request (the slower half spent 20 s on the Running Object Table before attaching through the class object); and 2 refusals that forced nothing - one behind a second POP3 logon prompt, one when it could not attach - the two cases the multi-prompt cancel and the class-object attach were then added for.** One of the 16, before its wait loop was fixed, restarted the guest and then sat waiting for a heartbeat drop it had missed; it now watches the boot time as well. `-SelfTest` (34 checks, pure) pins the session parser, the refusal codes and - by parsing this file - that it issues no forced shutdown, `Stop-VM`, `Restart-VM` or kill. **Since Q130 (a), 2026-10-03, it REFUSES A FROZEN GUEST** - one whose Hyper-V time synchronisation is off - in its preflight, exit 2, before anything changes: a restart brings that guest back at the real date, and a live run never restarts one. `-Refreeze`, for work outside a run only, restarts it and then sets its clock to where its own time had run to - measured on `OutlookAI-Unindexed`, the boot itself came back 7.07 days away from the guest's own time and the correction left it 0.0-0.2 s off (runbook §4.5). |
| `guest/OutlookMapiInterop.ps1` | **The name is historical: there is no MAPI in it any more.** It held ~550 lines of C# Extended MAPI interop - `IProfAdmin`, `IMsgServiceAdmin`, the table readers - whose central call was RUN 2026-09-16 AND FAILED (`MAPIAdminProfiles` returned S_OK; the QueryInterface for `IID_IProfAdmin` returned `E_NOINTERFACE`, Office LTSC 2024 16.0.17932.20884). It is **deleted** rather than kept as a fallback, because an unexercised second route is the bug this file was just bitten by - and every script dot-sourcing it was paying an `Add-Type` compile for code nothing could call. It is one `git show ac34a94` away. What remains is the shared guest layer: the `vmadmin` guard, the PST path normaliser, and one Outlook COM session helper whose release path is shared rather than copied. **Its REOPEN section records the ten-line experiment, RUN 2026-09-24 on `OutlookAI-Indexed`: the hypothesis is REFUTED.** The interop had declared `IProfAdmin` as `{00020379-...}`; Microsoft's `MAPIGuid.h` has `IID_IProfAdmin` = `{0002031C-...}`, and on this build `QueryInterface` for `00020379` returns `0x80004002` while `0002031C` returns `S_OK` with the same pointer. The `E_NOINTERFACE` was the declaration, not Office - `IMsgServiceAdmin` and `IMsgServiceAdmin2` were declared with wrong IIDs too. Nothing was rebuilt on it (knowledge only, by decision). **Dot-sourced, never run directly.** |
| `guest/New-OutlookProfile.ps1` | Creates an Outlook profile with no GUI by writing a `.prf` and pointing `ImportPRF` at it, each PST under an exact display name; also `-Preflight` (read-only), `-Verify` (`-WithOutlook` adds the COM read), `-ClearImportPrf` and `-SelfTest`. **RUN 2026-09-24 on `OAI-UNINDEXED`, from CP-05. The import WORKS** - `ImportPRF` consumed within 5 s, the profile created and made default, every named PST created (two in one `.prf`: the repeated service block is confirmed) - **and the account-less profile it makes does NOT open unattended**: Outlook stops on "Email Account Setup" at every start (First-Run absent, and put back) and COM reads "You are not connected". So `-Execute` now **refuses unless `-AcceptAccountWizard`** and names the unattended route, measured end to end the same day: `OUTLOOK.EXE /PIM <name>`, then `guest/Add-OutlookPstStore.ps1` per store - which `-Verify -WithOutlook` then passes. The run also found `-Verify` dead on its first line (a script-scope `foreach ($store ...)` was the `[string[]]` `-Store` parameter; `-SelfTest` now reads its own syntax tree for that), a stray-PST scan blind to `ForcePSTPath`, and a mail-account count that counted the profile's data files. `-Verify` removes a lingering `ImportPRF` once the import has run (§4b-i). `-SelfTest`: 154 assertions, 0 failures. |
| `guest/Add-OutlookPstStore.ps1` | Adds a PST to the profile Outlook is running, with an **exact** display name: `NameSpace.AddStoreEx` and then a rename of the store's root folder. Needs Outlook **running**, works on the profile Outlook has open and refuses if that is not the one named, matches stores on `FilePath`. `-NameProbe` is **gone**: Outlook accepts `@` in a store's display name (runbook section 8a, item 2). **RUN 2026-09-24 from CP-05, every path, unchanged: it works** - `AddStoreEx` returned at once (no spin), `Store.DisplayName` followed the rename, `@` included; a re-run is a no-op, a new name renames without a second attach, a taken name and the wrong profile are refused before anything runs; and into a fresh `/PIM` profile it made the corpus-profile shape `guest/New-OutlookProfile.ps1` now points at. `-SelfTest`: 39 assertions, 0 failures. |
| `guest/Set-DefaultOutlookProfile.ps1` | Switches the default profile and switches the profile prompt off, through the HKCU `DefaultProfile` and `PickLogonProfile` values (the `IProfAdmin` route failed on a wrong IID declaration, not on Office - see the interop row). **RUN 2026-09-24 from CP-05 and it works end to end**: a profile that does not exist is refused with the key's own last-write time unchanged, a running Outlook is refused, both values read back, and after a restart Outlook opened the named profile with no prompt - confirmed over COM. `-SelfTest` pins its decisions. Matters more than it looks: the corpus tool LOGS ON with the default profile and does not attach to whatever Outlook is running, so the wrong default makes a corpus build refuse. `-CreateEmpty` makes the named profile first, empty, and refuses one that is there: Outlook's next start then opens its own account setup (2026-12-28, runbook §4.21). |
| `guest/Rename-OutlookStore.ps1` | Renames a store to an exact display name, which the tier profile needs because Outlook names the store it mints 'Outlook Data File' and section 2.6 requires the hub store to be named as an SMTP address. **MEASURED WORKING 2026-09-15** - and it settles a question no documentation could: `Store.DisplayName` is read-only, but it DOES follow a rename of the store's root folder, `@` and all, without breaking the account's delivery-store binding. **Guarded since 2026-09-24** - its banner claimed an identity check it did not have, so on the workstation it would have renamed a real store; it now calls the `vmadmin` guard first and needs `guest/OutlookMapiInterop.ps1` staged beside it. Refused on the workstation with no COM object requested; renamed the minted store as vmadmin in both §1 rehearsals, and is a no-op when run twice. |
| `guest/tier-profile-forcepst.prf` | **The one that works, and `New-TierProfile.ps1`'s default since 2026-09-24.** A PRF with no PST service and no `DefaultStore`: Outlook mints the POP3 account's delivery store itself under `ForcePSTPath` - which `New-TierProfile.ps1 -Execute` now writes - and a store Outlook mints is a store Outlook binds, the step a text file cannot perform. Imported on both guests 2026-09-15/16, and from `CP-02` twice on 2026-09-24 by the scripts alone: `DeliveryStore` and its Drafts folder resolve (§1 says which order binds at the first start). Its banner used to say it had never been imported. |
| `guest/Set-OfficeFirstRunSuppressed.ps1` | Suppresses Office's own first-run dialogs and pins CLASSIC Outlook. `ImportPRF` silences the profile wizard and nothing else - a guest with a perfect profile still came up on "Your privacy matters", and a dialog on an unattended guest is a hang, not a prompt. **Run 2026-09-24 from `CP-02`, twice: all 13 values written and read back; at Outlook's first start after it (every visible window enumerated, in one of the two runs) the only dialog was the POP3 password prompt.** The one-time "Check out our new look" dialog of the **second** start it suppresses since 2026-12-31. Guarded since 2026-09-24 (it had written Office policy values on any machine). It had also run before, from hand-run scratch that then deleted the three values it writes inside the Outlook key - `CP-05` lacks exactly those (`guest/New-TierProfile.ps1` banner). **Repaired on `OAI-UNINDEXED` 2026-09-24**: `-Verify` showed exactly those three missing, `-Execute` put them back, and they read 13 of 13 again after two Outlook starts and exits (`CP-06-FIRSTRUN-REPAIRED`). |
| `guest/Set-OutlookProgrammaticAccess.ps1` | **Q80: auto-approves Outlook's programmatic-access prompts on an offline test guest.** Writes the documented per-user Outlook security Group Policy under `HKCU\Software\Policies\Microsoft\Office\16.0\Outlook\Security` - `AdminSecurityMode` 3 ("use the security policy from the GPO settings") and eight `PromptOOM*` values at 2 ("Automatically approve"), every object-model category Microsoft documents (KB 926512; the Intune Office baseline reference says Outlook Security Mode must be set for any of them to apply) - rather than the machine-wide Trust Center value `ObjectModelGuard` (KB 3189806), which switches the guard off altogether and whose HKLM home is virtualised under Click-to-Run; the banner has the sources and the reasons. `-Execute` refuses while Outlook runs; `-Verify` is not a read-back: in session 1 it reads `Account.SmtpAddress` over COM from a child job inside a time limit, watches the session for a guard prompt, answers any prompt Deny so it never leaves a hang, and fails on it. Guarded on two axes (`vmadmin` and an `OAI-` computer name). **RUN 2026-09-24 on `OAI-UNINDEXED`**: a control with the values absent `PROMPTED` 0.7 s after the read; with them, `NO-PROMPT` (16 ms); every mode refused on the maintainer's workstation with its policy key unchanged. `-SelfTest`: 43 checks under 5.1 and 7. |
| `guest/Set-AccountSignature.ps1` | Gives the identity account its signature, by driving the shipped `manage_signature` tool rather than improvising. Runs **after** the accounts exist. **Run twice**: with the old server on `OAI-UNINDEXED` it bound the data-file entry and still printed `Verified`; with the fixed server on `OAI-INDEXED`, the account's own entry. Run it at Outlook's integrity level (its banner). Its stdio client is `guest/McpStdioClient.ps1` since 2026-11-18, which also stops it at a refusal of the tool's own, where it used to read only a JSON-RPC error. A run on a signature that already exists is an update, and an update sends every rendition the signature has (Q205 (d)): give `-BodyHtml` and `-BodyRtf` beside `-BodyText`, or the tool refuses it and writes nothing. |
| `guest/McpStdioClient.ps1` | **The one stdio client of the shipped MCP server (2026-11-18, Q154).** Dot-sourced, runs nothing: start the server, send a request and match its reply by id, call a tool - a JSON-RPC error or the tool's own refusal throws with what the server said - and stop it, reading its standard error all along so a full pipe never stops it. It can also start the server without the initialize, send a request now and read its reply later, give back nothing for a silence instead of throwing, keep a read that outlives a reply's time for the next one, end several sessions at once and kill a server that will not end. The shape `guest/Invoke-GuestMeasure.ps1` proved; `guest/Set-AccountSignature.ps1`, `guest/Set-SignatureSettings.ps1`, `guest/Invoke-GuestMeasure.ps1` and `guest/Measure-PinWindows.ps1` use it - the last two had clients of their own until 2026-11-18 - and `guest/Set-SignatureSettings.ps1 -SelfTest` holds it: its pure parts, and a stand-in server it talks to. |
| `guest/Serve-SearchServiceRequests.ps1` | **What a live test may not do to Windows Search itself, done for it on request (2026-12-26, question 260).** `-Start` registers a task of the guest's SYSTEM account that answers request files: stop, start or end the service, throw the index away, trace its queries, freeze the processes that read mails for it or end them at their work, fill the disk, have Windows ask for administrator rights again. Started by the runner's `-SearchServiceRequests`; refuses any computer but an Outlook test guest. |
| `guest/Set-SearchRepairTestState.ps1` | **What the live tests of a search's repairs need of a guest, made once before the suite (2026-12-28, question 260).** Two services that do nothing and depend on Windows Search, one of which can be told not to start, and `ConsentPromptBehaviorAdmin` 0, with which Windows gives a program that asks for them administrator rights without its question. Run by the runner's `-SearchRepairs`, elevated; refuses any computer but an Outlook test guest. It has no undo: the checkpoint restored at the end of the run is. Run 2026-12-29 on `OutlookAI-Indexed`. |
| `guest/Set-SignatureSettings.ps1` | **A signature setting an administrator makes, before Outlook starts (2026-11-18, Q200 (a) and Q201).** `-Scenario GroupPolicy`: Group Policy's `NewSignature` and `ReplySignature` under `HKCU\Software\Policies\Microsoft\Office\16.0\Common\MailSettings`; `-Scenario Preference`: the same two in Outlook's own `Common\MailSettings`; `-Scenario PreferenceNoOwnNew`: the deployed setting again, with the hub's own default for replies instead of new mail; `-Scenario NoSetting`: the control - the hub's own defaults for both, their test signatures, and no registry value. Each setting names test signatures, and the hub account gets one default of its own beside them - for replies under the policy and under PreferenceNoOwnNew, for new mail under Preference - so each run ranks the setting against the account's own for one scope and shows the setting alone for the other. The values are REG_EXPAND_SZ unless `-ValueKind String`. The signatures and defaults go through the shipped `manage_signature` over stdio (`guest/McpStdioClient.ps1`), before the registry values, which it refuses afterwards. `-Execute` refuses unless elevated, on a test guest that is not the Exchange VM, with Outlook closed and nothing of its plan already there; then makes it and says `SET` or `NOT-SET`. `-Verify` reads it back; `-SelfTest` is pure. `host/Invoke-LiveTierOnGuest.ps1 -SignatureSettings` runs it between the frozen-clock guard and Outlook's start; the checkpoint restored at the end of the run undoes it. Runbook section 4.14. It refuses the Exchange VM but for `NoSetting` in that VM's second profile, `OutlookAI-Shared`, and there only while the policies that keep signatures out of the mailbox stand (2026-12-28, runbook §4.21). |
| `guest/Install-MailSink.ps1` | Installs **Inbucket 3.1.1** as the loopback sink the POP3 accounts point at, from a **staged** package - never a download - pinned by a mandatory, undefaulted SHA-256. A SYSTEM scheduled task starts it at boot through a generated launcher, because Inbucket takes its configuration from the environment only and is not a Windows service. `-Verify` **proves the round trip over raw sockets** rather than reporting open ports: an empty POP3 password accepted, a submitted message returned byte-intact through every dot-stuffing case and a base64 attachment, `TOP` working, one mailbox blind to another's mail, numbers fixed after `DELE`, deletes only at `QUIT`, nothing resurrected and no id reused after a restart. It writes to and deletes from two probe mailboxes of its own only - no account reads them - and opens the accounts' mailboxes read-only. Touches no Outlook, no MAPI and no mail item. **RUN 2026-09-24 on `OAI-UNINDEXED`: `SINK-READY` at the first `-Execute`**, every check passing, and again after a graceful restart with the sink started 7 s after boot; `-SelfTest` 104 assertions on the guest's 5.1. Its own log is written through a 4 KB buffer, so read it after more has been logged (its banner). `-Uninstall` not yet run on a guest. Replaces the smtp4dev version, which never ran. |
| `guest/Set-OutlookIndexingDisabled.ps1` | Sets a guest's Outlook index state in BOTH directions, then proves it by asking the SERVICE and the CATALOG - never by reading back what it wrote. `-Execute` takes Outlook OUT: a user EXCLUDE rule for `mapi16://{SID}/`, then a wait for the indexer to purge any Outlook row crawled before it (`-PurgeMinutes`), and only then the documented policy `PreventIndexingOutlook = 1` and a service restart - an order that is a measured finding, not a style (below). `-Enable -Execute` puts it IN: policy 0, plus the search root and a user INCLUDE rule. Both go through the Crawl Scope Manager API in `guest/SearchCrawlScope.cs`, **which must be staged beside it**, and both are read back with `IncludedInCrawlScopeEx` and refused if the service disagrees. It never disables the Windows Search service (a machine with no indexer is the product's "index unreachable" branch, not a store with no frontier) and never writes a crawl-scope registry key (an administrator cannot - measured on Q68, which made that layer read-only). `-Verify` reports the service's own verdict and reason for the scope, every mapi rule and root it holds, the catalog's status and items-to-index counters, and - twice, `-SettleMinutes` apart - the Outlook rows PER STORE. Five verdicts; `INDEXED` now means the crawl has FINISHED (the same count on both readings, nothing queued, at least `-MinimumOutlookRows`). **RUN 2026-09-24 on `OutlookAI-Indexed`, both directions (Q69):** from a clean checkpoint `-Enable -Execute` put the scope in (`included=True reason=USER`), and with Outlook started non-elevated `-Verify -WaitMinutes 30 -MinimumOutlookRows 20000` said `INDEXED` once the crawl had finished (7.6 to 9.6 minutes, four runs; 20,048 rows over three stores). From that indexed checkpoint `-Execute` wrote the rule, watched the indexer purge all 20,048 rows itself in 4.5 minutes, then wrote the policy and restarted the service: `UNINDEXED`, reason `USER` - and still `UNINDEXED` after a non-elevated Outlook had run 5 minutes on top of it and the guest had been restarted. The order it used before - policy, rule and restart in one go - purged nothing (all 20,048 rows still there after a reboot), and neither did the rule followed by a restart; `-RebuildCatalog` then removed them at once. The policy on its own is not a crawl-scope rule at all: the service still reports the scope IN. `-Verify` now re-reads the service with every reading, after one taken seconds after a restart judged a live catalog `NO-INDEXER` on a stale "Stopped". **And its row count runs under a timeout of its own since 2026-10-03** (`$CountCommandTimeoutSeconds`, 900 s): with the 160,000-item corpus in, ADO's default 30 s ended both readings with `QUERY_E_TIMEDOUT` (`0x80041607`) at 180,989 catalog items, and a probe that fails is `NO-INDEXER` - on an idle, complete index. With it, `INDEXED`, 180,518 rows, about 70 s a reading (runbook §4.2d). The TOP 1 probes keep the default. History: the 2026-09-16 `UNINDEXED` on `OutlookAI-Unindexed` proved only that that guest held no Outlook row - it had never had Outlook in scope either. `-SelfTest` (24 checks, pure) drives the verdict table, pins that the file writes no crawl-scope registry key, that the exclusion runs rule > purge wait > policy > restart and that every reading re-reads the scope and the service, and compiles the interop and checks every IID and vtable slot. |
| `guest/Start-OutlookUnelevated.ps1` | Starts Outlook on a named profile in the interactive session **WITHOUT elevation** - a one-shot interactive task at `RunLevel Limited`, the token a user double-clicking Outlook gets - and returns once its main window is up, having read the new OUTLOOK.EXE's token and FAILED if it came up elevated anyway. Exists because an elevated Outlook never feeds the Windows Search index (measured, `Docs/live-tier-on-the-vm.md` section 8 item 22) and `guest/Register-InteractiveTask.ps1` - the only other route into session 1 - was `RunLevel Highest` only (Limited since 2026-09-24, and still Highest by default). Refuses while Outlook is already running and refuses a profile that does not exist (the profile picker would be a hang). Starts Outlook and nothing else - no COM, no mail item, never quits it; `host/Restart-Guest.ps1` does that. Section 1 step 8c. **RUN 2026-09-24 on `OutlookAI-Indexed` 9 times: the Explorer window up 3 to 7 s after the start, and the token NOT elevated every time; once it refused, correctly, because an Outlook was already running.** **It waits 20 minutes for the window since 2026-11-18** - 10 before, which the indexed guests' Outlook overran in eight runs while the host's processors were saturated - and when the time runs out it logs Outlook's processor time, the share of it in the last minute, and its visible windows, so a slow start can be told from a blocked one. Every wait in it runs on a stopwatch, never on the wall clock (`Docs/live-tier-on-the-vm.md` section 4.5). `-SelfTest` (25 checks, pure). |
| `guest/Measure-PinWindows.ps1` | **Q118's probe - RUN 2026-10-03 on `OAI-UNINDEXED`, ten scenarios, the results in `McpServer/Docs/com-host.md` ("Pins left behind, measured").** Drives the staged server over stdio as an MCP client does - `initialize`, then `list_folders` and nothing else - against an Outlook started the way a user starts it (visible, NOT elevated) or started headless by a session; ends each session normally (stdin closed), several at once, or by killing its COM host only. Around every step a child process that releases everything and exits counts `Application.Explorers` with each one's window (`IOleWindow`, `IsWindowVisible`), what `ActiveExplorer()` returns, the Inspectors, every store's Outbox and every top-level OUTLOOK.EXE window. Then it ends Outlook by `Application.Quit()`, File > Exit or the window's close button (UI Automation), each only under mailbox-safety rule 7, and times whether OUTLOOK.EXE leaves; one that stays is ended by closing its hidden Explorers - never killed. Run it through `guest/Register-InteractiveTask.ps1 -RunLevel Limited`, staged beside it, `guest/OutlookMapiInterop.ps1`, `guest/McpStdioClient.ps1`, `guest/ScriptHelpers.ps1` and `McpServer/OutlookAI.Core.AddIn/NativeWindows.cs`; guarded (`vmadmin` and an `OAI-` computer name that is not the build VM's). `-SelfTest` compiles its helper types and pins the JSON-RPC framing, the rule-7 decision, the scenario table and that `Stop-Process` reaches only a COM host or its own child probe. |
| `guest/Measure-TrustRemoval.ps1` | **The leaked signing key's probe (Q193 follow-ups) - RUN 2026-11-17 on `OutlookAI-Unindexed2`, `Docs/live-tier-on-the-vm.md` section 4.8 the record.** Run through `host/Invoke-TrustRemovalProbe.ps1`, never by hand. `-Scenario RootStorePrompt`: a throwaway certificate made in memory, put into the user's Root store and taken out again with certutil started exactly as `Installer.iss` starts it (the 32-bit certutil, hidden, a console of its own); every prompt recorded - owner, title, text, when it was shown, its default button, its UI Automation tree - and answered (UI Automation when the button offers Invoke, the dialog's own WM_COMMAND when it does not); after every case whether Windows lists the certificate, trusts it as a root and names it in ProtectedRoots; and the route with no certutil, its registry key deleted and written back. `-Scenario InstallerCleanup`: the compiled installer and then its uninstaller, `/VERYSILENT`, each against VSTO trust entries planted for the leaked key in three spellings and for other keys - the leaked ones must go and nothing else, and each round must have installed or uninstalled. `-Execute` to act; the guard refuses anything but `vmadmin` on an `OAI-` guest that is not the build or Exchange VM. |
| `host/Invoke-TrustRemovalProbe.ps1` | **Runs that probe in one call (2026-11-17)**: refuses anything but an Outlook guest or its clone and a guest somebody else has leased, takes the lease, restores the guest's frozen checkpoint, stages the probe beside `guest/Register-InteractiveTask.ps1` and the two files it dot-sources, `guest/OutlookMapiInterop.ps1` and `guest/ScriptHelpers.ps1` (and for `InstallerCleanup` the compiled installer and its `Installer.iss`), runs it at `-RunLevel Limited` - `Highest` for `InstallerCleanup` on these guests, whose add-in was first installed from an elevated task: at `Limited` its uninstaller ended with exit 1 having done nothing, elevated it worked - fetches the results into `.work/trust-removal-runs/<run>/`, and restores the checkpoint, saves the guest and releases the lease on every path. `-Execute` to act. Exit 0 the probe passed, 1 it failed, 3 not run, 4 refused. |
| `host/Invoke-ReleaseRehearsal.ps1` | **The release candidate as people get it, in one call (2026-12-28)**: `-Candidate <the signed OutlookAI-v*.exe of a release dry run> -Execute`. The latest published release is installed on an unindexed Outlook guest, updates itself to the candidate, shows its Settings button, its switch per AI app and one request from its pane, with a picture of each, is uninstalled and installed again. Five more cases, each on the restored guest, `-Cases` for some of them: an uninstall ended half-way, the candidate on a PC that never had OutlookAI, an update that finds a file in use, is cancelled or is ended by force, with an uninstall while Outlook is open, and the update while Microsoft's .NET runtime cannot be had or stops half-way. `-Cases PaneOnly` looks at the pane alone, and `-Cases NoCertificate` at what Outlook does when setup could not install the certificate. The practice cases `OpenChat`, `NextUpdate`, `BusyPc` and `OtherPc` run when they are named too (2026-12-29): chats of Claude Code and Codex that are open across an update, the update after this one, an Outlook that is busy, a full disk, another Windows user; `-Next <a later installer>` is what an installed candidate finds, and `-LimitMinutes` ends a run that takes longer. `-AiApps <folder>`, by default `.work\media\ai-apps`, holds copies of `claude.exe` and `codex.exe`, never logged in, for what the update leaves in their settings; without it the run goes without them and says so. `-ClaudeCodeOff` is the person who had told the released version not to register in Claude Code. It checks the candidate as an installed updater does (name, version, certificate, 50 MB), waits its turn as the runners do, stages, runs the guest half phase by phase and rests the guest on every path; `.work/release-rehearsals/<run>/summary.txt` says every check. Exit 0 pass, 1 a check failed, 3 not run, 4 refused. `Docs/live-tier-on-the-vm.md` section 4.19: the record, and what it leaves unproven. |
| `guest/Measure-ReleaseRehearsal.ps1` | The guest half of `host/Invoke-ReleaseRehearsal.ps1`, never run by hand. `-Phase Prepare` takes out the add-in the checkpoint holds and sets up a loopback server that answers for GitHub and for Microsoft's .NET download, under a certificate only that guest trusts; then the released version is installed, started, closed, updated by its own updater, started again, asked from the pane - by a stand-in for Claude Code, the live pane tests' own - looked at on screens at 125, 150 and 200 %, its error read from the screen by Windows' own text recognition, uninstalled and installed again; the other cases have phases of their own, which its header names. It works as a person does: Explorer's token, the windows' own buttons, a real pointer. It writes into one new mail's window through the pane, never saves and never sends. |
| `guest/RehearsalPractice.ps1` | **Dot-sourced by `guest/Measure-ReleaseRehearsal.ps1`, runs nothing (2026-12-29)**: the phases of the practice cases. The chats in them are the real Claude Code and Codex, never logged in, each opened in the ways a person has one: in a terminal, typed into and read from its console, and without a window, as Claude Code's editor extension and Codex' own app run it. `guest/Measure-ReleaseRehearsal.ps1 -SelfTest` holds its pure parts, and `OpenChat.cs` compiled and running. |
| `guest/OpenChat.cs` | **Not a script: C# source that `guest/RehearsalPractice.ps1` compiles with Windows' own compiler (2026-12-29).** The stand-in for Anthropic's and OpenAI's services, on the guest: asked which mail accounts there are, it has the chat call the mail tool `list_accounts` and repeats what that said, with a line in its log for every request. It also types into a program's console window and reads what stands there. C# 5. |
| `guest/SearchCrawlScope.cs` | **Not a script: C# source that the guest scripts compile with `Add-Type`.** The hand-declared COM interop for the Windows Search Crawl Scope Manager - `ISearchManager`, `ISearchCatalogManager`, `ISearchCrawlScopeManager`, `ISearchRoot`, `ISearchScopeRule` and their two enumerators, every method of each in `SearchAPI.h` (Windows SDK 10.0.26100.0) vtable order, each IID and each method carrying the header line it came from - plus the few helpers the scripts call: read the rules, roots and the service's own inclusion verdict, write one user rule (and its root) with `SaveAll`, read the catalog's counters, reset the catalog. These interfaces have no type library, so nothing can late-bind to them; a wrong IID fails loudly and a wrong slot silently calls a different method, which is why **two independent pins** exist: `T1/SearchCrawlScopeInteropTests` (the file is linked into the test project; start and end slot from the CLR, methods in metadata order, IIDs, against a transcribed header table) and `guest/Set-OutlookIndexingDisabled.ps1 -SelfTest` (Windows PowerShell 5.1's compiler, `Marshal.GetComSlotForMethodInfo` per method, its own IID table). Both were mutation-tested: a swapped pair, a wrong IID and a dropped method each fail both. C# 5 only; the loader strips its `#nullable` line, which that compiler rejects. **Guest-side on purpose, not in `OutlookAI.RemediationTools`**: that console also runs against the maintainer's real profile, and a writer of the machine's search scope has no business in it; `Add-Type` needs only the .NET Framework compiler every guest already has (no SDK, no .NET 10 runtime, nothing the Dependencies rule forbids), and the file is still pinned in CI because the test project links it. **Stage it beside `Set-OutlookIndexingDisabled.ps1`.** |
| `guest/Add-IdentityAccount.ps1` | Builds the **identity account** of `Docs/live-tier-on-the-vm.md` §2.8b - a second POP3 account in the tier profile with its **own** delivery store, `identity@vm.invalid`. Four phases, because they alternate between Outlook closed and running and the script never starts or stops Outlook: `-Phase Import` (renders `identity-account.prf`, `ImportPRF`), then `guest/Add-OutlookPstStore.ps1` attaches and names `identity.pst`, `-Phase CaptureStore` (reads that store's `StoreID` and Inbox `EntryID` over COM), `-Phase Bind` (writes those bytes into the account's `Delivery Store EntryID` / `Delivery Folder EntryID` - **the one undocumented step**), `-Phase Verify` (every account's delivery store and Drafts over COM, no two sharing). **RUN 2026-09-24 ON `OutlookAI-Indexed` END TO END, AND IT WORKS** - two accounts, two stores, each on its own, surviving a restart; checkpoint `CP-09-IDENTITY-ACCOUNT`. **RUN AGAIN on `OutlookAI-Unindexed` the same day, same result** (`CP-10-IDENTITY-ACCOUNT`), adding three measured facts now in its banner: the identity account prompts for its POP3 password until `New-TierProfile.ps1 -StoreSinkPassword -Execute` runs after Bind; closing Outlook needs a graceful quit, not a guest restart; and with Q80 applied `-TrySmtpAddress` reads both addresses with no prompt. A `.prf` alone cannot do it: measured the same day, Outlook binds an appended account to the profile's default store. **Both of those runs bound the account to the PST's hidden ROOT, not an Inbox** (runbook §4.1 step 6, defect 4: `identity.pst`, attached by `AddStoreEx`, has no Inbox, and `GetDefaultFolder(6)` handed back the root). **Since later that day - host-side, `-SelfTest` only, not yet run on a guest -** `-Phase CaptureStore` finds the Inbox only through the store's `PR_VALID_FOLDER_MASK` and REFUSES a delivery folder that is the root (or Top of Outlook data file, or a search root), nameless, or outside the visible tree; `-Phase Bind` refuses the same, and refuses a capture written before the check; `-Phase Verify` reads the account's `Delivery Folder EntryID` and fails on the root; and no phase creates Drafts any more (its designation is read instead). So on both guests as they stand CaptureStore refuses. **The fix, decided 2026-09-27 (Q87 (a)) and run on `OutlookAI-Unindexed` the same day: the identity store is MINTED** - `-Phase Mint` (Outlook closed: refuses a pending `ImportPRF`, an existing mint profile and a missing `ForcePSTPath`, and records the PSTs already there), `OUTLOOK.EXE /PIM IdentityMint`, `-Phase CaptureMint` (the one new default store of that profile: a designated, visible Inbox and not one item, and its path recorded), `guest/Rename-OutlookStore.ps1`, then the attach, CaptureStore, Bind and Verify above on that file, which the later phases take from the mint record. Measured by hand and then run as the phases, each from `CP-09B-EXCLUDED-RESTAGED`: CaptureStore PASSES from the tier profile and Verify says the account delivers into `Inbox` (node id `0x8082`) - checkpoint `CP-10B-IDENTITY-REAL-INBOX` (runbook §4.1b). **And on `OutlookAI-Indexed` the same day**, rebuilt from `CP-08B-RESTORED-BEFORE-IDENTITY` on the same route: CaptureStore passed from the tier profile and Verify says the account delivers into `Inbox` - `CP-09C-IDENTITY-REAL-INBOX` (runbook §4.2b). So "on both guests as they stand CaptureStore refuses" no longer holds: on both guests' current lines it passes (corrected 2026-09-27). `-SelfTest` (61 checks, pure, under 5.1 and 7). Needs `OutlookMapiInterop.ps1` beside it. |
| `guest/Reset-HubPopulation.ps1` | **The hub's per-run rebuild - decided 2026-09-24 (question D, option (a)): a script step every run procedure calls FIRST**, the ImportPRF pattern, not a paragraph somebody must remember. Guest only, session 1, through `guest/Register-InteractiveTask.ps1 -TimeoutSeconds 3600`. Everything it needs comes from the guest's own live-test settings: the hub (`testHubStoreDisplayName`), the manifest (`hubPopulationManifestPath`, whose file name is the population id) and whether to wait for the index (the hub in `indexedStoreDisplayNames`); the seed and the old anchor come off the manifest's header. With `-Execute`: refuses a Production profile, a running Outlook (it quits none it did not start) and a pending `ImportPRF`; makes the account-less profile the default, starts Outlook and waits 180 s, `corpus-teardown --execute` by the old anchor (two keys), moves the old manifest to `hub-history\<id>.<anchor>.jsonl`, `corpus-build --execute` against NOW and reads the new header back, quits the Outlook it started under mailbox-safety rule 7 (attached through the Running Object Table, every Outbox proven empty by its mask, no open window), switches back to the tier profile, starts Outlook NOT elevated through `guest/Start-OutlookUnelevated.ps1` (an elevated Outlook never feeds the index), and on the indexed guest runs `corpus-indexed` until the index holds the whole population. It ends by printing how long the frontier test can still catch a local-time misreading - 55 min after the newest item in a W. Europe winter - and this guest's opt-in value and filter for §4c's run. Stage it beside `guest/OutlookMapiInterop.ps1`, `guest/ScriptHelpers.ps1`, `guest/Set-DefaultOutlookProfile.ps1` and `guest/Start-OutlookUnelevated.ps1`. Every stop says how to resume; a quit that does not complete says restart the guest with `host/Restart-Guest.ps1 -Execute` and `-SkipRebuild`. **Run on `OAI-UNINDEXED` 2026-10-03, twice, and it worked end to end** (runbook §4.1d): `-SelfTest` 79/0 there under Windows PowerShell 5.1, the dry run, then `-Execute` - teardown to 0 remaining, 56 of 56 built, censused and read back, the quit in 2 s, Outlook back on the tier profile NOT elevated, the margin, opt-in and filter printed. **And on `OAI-INDEXED` 2026-10-03, at `-RunLevel Limited`, with the index wait** (runbook §4.2c): the hub's undated contacts kept by `--undated-contacts` on every verb (read off the manifest's shape key, Q98 (f)), both Outlooks started directly and NOT elevated, the index holding all 68 at its first ask. It refuses to `-Execute` elevated wherever the hub is indexed. No live run has read either guest's result yet, and each teardown leaves the hub's two emptied subfolders in its Deleted Items (runbook §3b item 7). `-SelfTest` 79 assertions under 5.1 and 7 on the host too, and the guest guard refuses it on the workstation. |
| `guest/Reset-OutlookOfflineStore.ps1` | **The Exchange VM's repair after a checkpoint restore (2026-10-08).** Sets every `.ost` in the autologon user's `%LOCALAPPDATA%\Microsoft\Outlook` aside - renamed `<name>.ost.stale-<UTC stamp>`, never deleted - so that the next Outlook start makes new ones and downloads both mailboxes afresh. A checkpoint restores the guest's disk and nothing on the Exchange server, so after a write run the restored `.ost` is older than the server and Outlook refuses it at its next start ("Outlook is using an old copy of your Outlook data file", measured on the second write run). Guest only, session 0 over PowerShell Direct, with Outlook CLOSED (`host/Restart-Guest.ps1 -Execute` first); it refuses a running Outlook and, through the guest guard, any machine but a testbed guest. `-Execute` renames; without it, a dry run. `host/Invoke-LiveTierOnGuest.ps1` calls it only when `-Checkpoint` names one: by default the Exchange VM's state is carried forward and its data files stay current. New data files are new stores to Windows Search, and the set-aside files' roots stay beside theirs: on 2026-11-17 the live tier's scope finder, which never guesses between two roots of one name (`T2/LiveIndexScopes.cs`), found none for the test account, and six index tests failed. So the runner calls it with `-ResetSearchIndex` - Windows Search rebuilds its catalog from nothing, in session 0 - and, once Outlook runs, `-WaitForIndexRoots` - in session 1, reading only, at most 20 minutes - until every store the staged settings index has exactly one root with something below it. `-SelfTest` for which files it renames and when a store is ready. `-TaggedRows <n>` with `-WaitForIndexRoots` also waits until that many live-tier mails are in the index (2026-12-28). |
| `guest/Set-OutlookStoreOrder.ps1` | **The order of the mailboxes in the Exchange VM's Outlook profile (2026-12-31).** Exchange adds the test account's mailbox to the profile by itself, online, before that account is added, and Outlook then gives that copy as the account's own mailbox. `-Execute` puts such copies last in the profile's list of stores, with Outlook closed, and says `STORE-ORDER-RIGHT`; without it, a dry run. Section 1d, E4. `-SelfTest` holds how the order is made. |
| `guest/ScriptHelpers.ps1` | **The helpers the scripts share, in one copy (Q154, Q166 (b), decision 215 (a)).** Dot-sourced, runs nothing, takes no parameters: today `Invoke-NativeCommand`, through which every program call goes so that Windows PowerShell 5.1 cannot end a script on a program's first stderr line; `Format-Seconds`, the runners' durations; and `Invoke-Logged`, `Show-LogTail`, `Format-Argument` and `Test-IsElevated`, with which the build and release scripts run a program into log files under a deadline and ask whether they run elevated; `Split-CommaList`, a list parameter's values one each, since `pwsh -File` hands over `'a','b'` as one string; `Say`, a line of progress after the time, appended to the calling script's own `$LogPath` when it has one; `Write-ReportLine`, a line of a report the calling script keeps in `$ReportLines` and writes out at its end; and the runners' `Stop-Refused`, `New-RunId`, `New-RunDirectory`, `ConvertFrom-TrxText`, `Get-LeaseDecision` and `Get-TaskExit`: a refusal, a run directory's name, the directory itself, claimed so that two runs started in the same second never share one, what a TRX file says, whether a test VM's lease is free, the run's own or somebody else's, and the exit code of a task on a guest; and `Get-VmHeartbeatStatus`, what a VM's heartbeat reads in Hyper-V's own words, for the two host scripts that print it; and `Test-GuestIdentity` and `Assert-TestbedGuestIdentity`, the guest guard - whether a session is a test guest's by its account and its computer name, and the refusal a script throws anywhere else, in its own words; and the Outlook profile scripts' helpers - the key Outlook keeps a user's settings and profiles under (`Get-OutlookKeyPath`), the profiles there, the profile a .prf names, what `-Verify` does about ImportPRF and whether a profile entry is a mail account; and `Assert-Elevated`, `Assert-Bitness` and `Assert-OutlookNotRunning`, the guards that refuse an unelevated session, a 32-bit PowerShell and a running Outlook, each in its script's own words; and `Write-LogLine`, a line printed and appended to the calling script's own log with no time before it; and `ConvertTo-SelfTestText`, a value as a self-test compares it; and `Get-ShortHash`, the short SHA-256 prefix a measurement prints where a value may not be; and `Get-TypeSource`, the source of one C# type over all its files, for a script that looks for something in it; and `Test-OutlookInThisSession` and `Connect-RunningOutlook`, the attach to the Outlook already running in the caller's own session - the Running Object Table first, the class factory only once an OUTLOOK.EXE is seen there, so it never starts one unless `-StartWithNoWindow` asks it to start one with no window, as `Measure-FolderIdResolution.ps1`'s cold read does - and which way it attached; and `Get-RunningOutlookAttachText`, those two as text, for the helper process that opens one of Outlook's modal dialogs - the Signatures dialog, Account Settings or Add Account - and is started with `-EncodedCommand`, so it has no file to dot-source them from, and for the job in which the add-in's installer asks a running Outlook whether the add-in is connected. And `Get-ProcessElevation`, whether another process's token is elevated, by its id - 1, 0, or -1 when it cannot be read - which a job or another machine's session is handed as text. And the add-in's VSTO trust and payload helpers that the guest's installer, `Tools/Switch-AddInBuild.ps1` and `host/Publish-AddInPayload.ps1` share: the URL a trust entry is keyed and compared by (`ConvertTo-InclusionUrl`, `Test-SameInclusionUrl`), a manifest's signing key and the comparison of two keys (`ConvertTo-RsaKeyValueXml`, `Get-ManifestSigningKeyXml`, `ConvertFrom-RsaKeyXml`, `Test-SameRsaKey`), the trust entries (`Get-InclusionEntries`), Outlook's hard-disable list (`Test-DisabledItemsMention`), and the payload manifest's shape (`Test-PayloadManifestShape`, with `Test-Sha256Text`, `Test-CommitText` and `Test-FourPartVersion`). A guest script that dot-sources it needs it beside itself, which step 4a stages. Here, in `guest/`, so that every route that carries the guest scripts to a machine carries it too; host scripts dot-source `..\guest\ScriptHelpers.ps1`, `Tools/` scripts `..\Testbed\guest\ScriptHelpers.ps1`. A dot-sourced `.ps1` and not a module, because under Windows PowerShell 5.1 a `.psm1` does not pass the caller's error settings through (measured 2026-11-18; the file's header says how). A script that must reach a machine on its own keeps a copy of what it needs there, marked `# travels-alone: <how>`, and `Tools/Checks/check-powershell-51.ps1` check 4 holds every copy to this file; what only its self-test needs it dot-sources inside `Invoke-SelfTest`, which runs in a whole checkout. |
| `guest/StagedLiveTestSettings.ps1` | **The one reader of the live-test settings a run stages on a guest (2026-11-17, Q189 (b)).** Dot-sourced, runs nothing: the staged file's path, `C:\OutlookAI-Q5\src\McpServer\OutlookAI.McpServer.Tests\live-fixtures\live-test-settings.json`, and `Get-SettingsValue` / `Get-StagedSettingsValue` / `Get-SettingsStrings`, so that a guest script names no real mailbox and reads the hub, a bystander or the indexed stores there instead. One copy for `guest/Reset-OutlookOfflineStore.ps1` and the three Exchange VM probes (AGENTS.md, Shared code); the live runner copies it in with every other file of `Testbed/guest`. `guest/Reset-OutlookOfflineStore.ps1 -SelfTest` holds its functions. |
| `guest/Measure-SignatureDialog.ps1` | **What Outlook's own Signatures dialog lets a user do under a signature setting, read-only (2026-11-18, Q156 (d)).** Run by `host/Invoke-LiveTierOnGuest.ps1 -SignatureSettings <scenario> -SignatureDialog` in the guest task, before the suite, with Outlook running: opens the dialog by Outlook's own command (`ExecuteMso('SignaturesStationeryDialog')` from a hidden helper), reads through UI Automation whether its New messages and Replies/forwards boxes are enabled and what they show, selects each test signature in its list to read whether Delete is enabled for it, and closes the dialog as Cancel does. The signature folder's files are hashed before and after. Writes a JSON reading the live test `LiveSignatureSettingsTests.SetBeforeOutlookStarted_TheSignaturesDialog_...` holds OutlookAI to. Its `-SelfTest` proves off its own and `guest/OutlookDialogUia.ps1`'s syntax trees that nothing but Cancel is pressed and nothing but the signature list is selected. |
| `guest/OutlookDialogUia.ps1` | **UI Automation over Outlook's own dialogs, one copy (2026-11-18, Q154).** Dot-sourced, runs nothing: opens the Signatures dialog by Outlook's own command from a helper process, finds windows and controls, walks a dialog's controls, closes a dialog only as Cancel does, and lists the signature folder. `guest/Measure-SignatureRoaming.ps1` and `guest/Measure-SignatureDialog.ps1` use it. |
| `guest/Measure-OfflineWindow.ps1` | **Q145 on the Exchange VM (2026-11-17): the test account's "Download email for the past" in the VM's own Outlook profile - a local profile change, made only there, the checkpoint restored afterwards.** `-Step Export`/`-Diff` read every value of every section of the profile and name what changed, by property tag; `-Step Read` opens Account Settings, selects the TEST account's row (by its address, checked against "delivers to" and the dialog's own header before anything is touched), opens its Change dialog and reads the slider - positions 1 to 11, 7 = "1 year" - and, under More Settings > Advanced, the box "Download shared folders", and closes both unchanged, or, when that box does not show, prints what the dialog held and a picture of it alone (`T2/LiveAccountCachedModeTests` runs this step to compare Outlook's own dialogs with what OutlookAI wrote); `-Step Set -Position n` sets it through UI Automation and confirms with Next and the finish page's own button; `-Step WriteMonths`, with Outlook closed, writes property 0x6649 only in a section that holds it AND carries the test account's address, and `-Step WritePair` the months and days together. Never the other account's setting. **Its second use, since 2026-12-30:** `host/Invoke-LiveTierOnGuest.ps1` writes All with `-Step WritePair` for the length of every ordinary run on that VM, because a search refuses a mailbox that is not kept whole, and puts the old period back on every way out or restores the checkpoint (runbook §4.23). |
| `guest/Set-WindowsUpdates.ps1` | **Windows' own updates on the Exchange VM (2026-12-30, runbook §4.23)**, the one test machine with internet, where Windows restarted under a live run. `-Pause`: Windows' own pause, as Settings sets it, for 35 days, read back from Windows' own status; Defender's signatures go on. `-Install`: holds Windows at its version, takes the pause off and installs what Windows would install by itself, one round a call, until `NONE-LEFT`; Outlook closed. `-Report -Since <UTC>`: what the event log says of updates and of restarts by Windows. `host/Invoke-LiveTierOnGuest.ps1` pauses at every run, reports after it, and installs with `-UpdateWindows`. |
| `guest/identity-account.prf` | The `.prf` template `Add-IdentityAccount.ps1` renders: `OverwriteProfile=Append` into the tier profile, one POP3 account, **no** service and **no** `DefaultStore`. Sections 6 and 7 verbatim from `tier-profile-forcepst.prf`. **Imported by Outlook on `OutlookAI-Indexed`, 2026-09-24.** |
| `guest/Build-Corpus.ps1` | plan, probe, build, census - with the committed parameters as defaults. **Run many times; it works.** It REFUSES EARLY, before anything touches COM, unless three preconditions hold: the default profile has no **mail** account, Outlook is already running and warm, and **`ImportPRF` is not set** (added 2026-09-24, §4b-i: fail-closed, and `-SkipPreflight` does not skip it). The first two were unchecked until the only build that ever succeeded was found to have satisfied both BY ACCIDENT - which cost five failed builds. It refuses and prints the remedy; it deliberately does NOT fix either condition, because silently rewriting the default profile changes the machine out from under the next step. **First guest run of the preflight, 2026-09-24 from CP-05:** with the tier profile default and Outlook closed it refused with both reasons and wrote nothing (manifest hash, corpus `.pst`, registry unchanged - only its own log); **and it refused the real corpus profile too** - it counted every entry of the account-manager key, and Outlook lists the profile's data file and address book there. Fixed to count mail accounts only, with the measured shapes pinned in `-SelfTest` (81 assertions). **After the fix, from a fresh CP-05** (`CorpusProfile` default, Outlook up 208 s) the preflight passed and the whole pipeline ran against that guest's existing corpus and exited 0: both probes verified, `created 0, already present 20,000, failed 0`, and the census found every ordinal exactly once, in the folder the plan names. With `ImportPRF` set it refused with three reasons, and with `-SkipPreflight` it still refused, on that one. **Guarded since 2026-09-24** (`Assert-TestbedGuest`): it used to rely on the preflight and the tool's own store guard to keep it off the workstation, and `-SkipPreflight` removes the first; now it refuses anywhere but a guest before the log, the expectation sheet, the preflight or the dry run - proven on the workstation - with only `-SelfTest` ahead of it. **And at 160,000 items on `OAI-INDEXED`, 2026-10-03** (runbook §4.2d): `-Store 'Corpus A' -CorpusId vm-indexed -Seed 7777 -Anchor 2026-10-03 -Count 160000`, at `-RunLevel Limited` against an unelevated Outlook, into a new store that is not the profile's default - placement `PostAsNote` into visible stand-ins, dates `PropertyAccessorDates` - `created 160,000 ... failed 0` in 01:20:53 (33.0 items/s), both censuses clean, 1 h 34 min from plan to the second census. Its output is captured per verb, so a long build shows nothing until it ends; the manifest, flushed per item, is what to watch. |
| `host/Get-TestbedMedia.ps1` | **Fetches and checks every install file** (2026-12-31): Windows, the .NET SDK, the mail sink, the VSTO runtime, RegisterAI and both Office versions, from the one list, `media/media.json`, into `.work\media\`. Without `-Execute` it says what is there and what is missing; with it, it downloads under another name, checks length and hash, and gives the file its own name only then. Office it fetches with Microsoft's Office Deployment Tool and the tracked configurations `media/office-*.xml`, checks file by file, and packs in one disc image a version. Windows has no address that lasts, so it names the page and checks what was put there by hand. `-Id` takes some of them. Exit 0 all right, 1 something open. `-SelfTest` holds the list, the configurations and `MEDIA.md` together. `MEDIA.md` says what each file is for. |
| `host/TestbedMedia.ps1` | **Not run on its own: dot-sourced** by the scripts that need an install file or a disc image: the list and an entry of it by id (`Get-TestbedMediaList`, `Get-TestbedMediaItem`), a file checked against length and hash (`Get-MediaFileProblem`), a download that gets its name once it is right (`Get-VerifiedDownload`), and a disc image of a folder, by `oscdimg.exe` where the Windows ADK is there and by what Windows has itself where it is not (`New-DiscImage`). |
| `host/Publish-LiveTierPayload.ps1` | **RUN 2026-09-17, first time, and it worked** - 21 s, 5 projects, 54 packages / 75.7 MB, feed check green on all five with every other source cleared. Stages the two halves an SDK does **not** buy, because the guest has no network and no clone: the suite's source as a `git archive` of a **named commit** (not the working tree, so no stale `obj/` carrying the host's package paths), and every NuGet package in the restore closure as an offline folder feed. It then re-restores the whole suite through a config that clears every source and fallback folder, so a feed short of one transitive package fails **on the host** rather than after 300 MB of copy-in. Host-only, so it takes no VM name. |
| `guest/Install-DotnetSdk.ps1` | Installs the .NET SDK from **staged** media - never a download - pinned by SHA-512, with the hash **mandatory and undefaulted**: a number nobody has compared against anything reads as verified. `-Verify` is four rungs rather than a read-back, because an installer exiting zero is not a machine that can run the suite: an SDK matching `-ExpectedSdkVersionPrefix` (`11.` by default since 2026-11-18, Q172) answers with an x64 RID; a throwaway project for that major, with no package reference, restores, builds and **runs** by that SDK - a `global.json` in its folder pins it, so a guest holding several SDKs proves the one asked for (which separates "SDK broken" from "feed missing"); `dotnet test --list-tests` discovers the real suite; and one pure T1 class actually executes. Where the suite is staged and builds with the SDK asked for, that throwaway project runs only after one of the last two failed, since they show all it does (2026-12-28). Four verdicts, only `TEST-READY` exits zero - and `INSTALLED`, from `-Execute -SkipVerify`, which only a frozen guest's new checkpoint uses: there every second before the checkpoint moves the frozen instant, so it is verified after (runbook section 4.12). Rung 4's filter is `Category!=Live` ANDed **in code**, and the script refuses a filter that is empty or mentions `Live`. **RUN 2026-09-17 on `OutlookAI-Indexed`: VERDICT TEST-READY** - 2,698 tests discovered, 17 executed, 0 failed, entirely offline. It reported `BROKEN` on the first attempt on a machine where everything had worked: `Start-Process -PassThru` leaves `.ExitCode` reading `$null` and every rung compared that against 0. The tell was an EMPTY exit code in the message, not a non-zero one. Fixed; see its banner. Reading `.Handle` narrowed that race without closing it: on 2026-11-18, on a saturated host, rung 1 read an empty code twice with the SDK listed below it. A rung passes on an unread code since then only when its own output proves the step - the SDK listed, the probe's sentinel, the tests counted - and says so; the failure message reads `(unread)`. **RUN 2026-10-03 on `OutlookAI-Build` (§1c)**: `-Execute` installed 10.0.401 in 84 s and `TEST-READY`, then `-Verify` from a new session after a graceful restart, `TEST-READY` again - 3,137 tests discovered at `35c152c`. Over PowerShell Direct it needs `Set-ExecutionPolicy -Scope Process Bypass -Force` first: a fresh guest's policy is Restricted on every scope, and the first attempt stopped on "running scripts is disabled". |
| `host/Invoke-TestsOnBuildVm.ps1` | **THE way the non-live suite and the script self-tests run (Q94, Q102; `AGENTS.md`)** - §1c. Tests one COMMIT - `-Ref`, positional, default `HEAD` of the checkout it runs from, so an agent tests its own worktree with no arguments - on `OutlookAI-Build`: `git archive` here, the runner lock, a lease, the base checkpoint `CP-04-SDK11-TEST-READY-UTC` restored and resumed, the guest's identity, time zone (UTC, Q126 (a)) and clock checked, the archive and `guest/Invoke-BuildVmRun.ps1` copied in and followed to the end, the results fetched, the checkpoint restored again and the VM saved. `-Filter` narrows the suite (ANDed with `Category!=Live` in the guest's code), `-SkipSuite`, `-SkipSelfTests` and `-SelfTestInclude` choose halves; results under `.work\build-vm-runs\<run>\` - `summary.txt`, `summary.json` (every list in it an array at every length), the TRX file and every log. Exit 0 pass, 1 fail, 2 does not build, 3 not tested, 4 refused. The guest's `run.json` and the TRX file decide wherever they came back - in its zip or, when it left none, read one by one with sharing - so an error on this side, a log held for a moment or a results file something else holds is no INFRA: proved 2026-10-03 on the run Q96 got as INFRA, which comes back FAIL with its log held 12 s and again with a results file held to the end (runbook §4.3, rows 21 to 25). **Since 2026-11-17 the VM is any member of the build POOL** - `OutlookAI-Build` and its clones, listed in `host/TestbedPool.ps1` and made by `host/New-TestbedClone.ps1` (§1c): a run takes whichever is free, one run per VM, each VM with an exclusive lock file of its own under `%SystemDrive%\OutlookAI-Testbed\build-vm\` (`OutlookAI-Build`'s still `runner.lock`, so an older checkout's run and a new one never share it), released by its process even if that dies; a caller queues while every member is busy, and `-VMName` pins one member. A lease taken on a VM by hand holds runs off that VM, and they take another. Every run starts a janitor - the same script, launched hidden through WMI so it outlives a caller that is stopped - which, if the run ends without its end line in `runs.log`, restores the checkpoint and saves the VM under the lock: proved 2026-10-03, the VM saved 22 s after its caller was killed mid-build (runbook §4.3). The revision's NuGet packages are ready before the VM is taken (`host/PackageFeedStore.ps1`, 2026-12-28), and the run adds to the VM's feed what that lacks; one the guest still misses gets the revision's closure staged here afresh by `host/Publish-LiveTierPayload.ps1`, once. The pool is a list, not a parameter, and every Hyper-V call targets the member the run holds - §4a says why that is not a default. **RUN 2026-10-03: `35c152c` - 3,005 total, 3,005 passed, 0 failed, 0 skipped, and all 18 self-tests passed, in 4 min 05 s.** `-SelfTest` pins the TRX reader, the verdict table, `summary.json`'s shape, the VM-name allowlist, that no command here stops, removes or checkpoints a VM, that this file, the guest script and `testbed.json`'s `buildVm` agree, and - on scratch files it locks itself - that a held log reads as Busy and never throws. |
| `host/RunCopies.ps1` | **What a test run leaves on this host that its commit can make again, and how it goes (2026-12-26).** Not run on its own: dot-sourced by both runners and by `host/Clear-RunCopies.ps1`. The list of a run's copies, the lock a run holds on its folder while it goes, and the removal: only the named paths, never through a link, at any path length, a file in use left and reported, a build tree unregistered through `git worktree remove` and left when it holds work or somebody locked it. Its banner says why the copies of a run that did not pass are kept for an hour, and why every checkout is cleared. |
| `host/Clear-RunCopies.ps1` | **The same by hand (2026-12-26)**, for every checkout, for one (`-RepoPath`) or for runs moved elsewhere (`-RunsRoot`). Says what would go; `-Execute` removes it; `-KeepMinutes 0`, with one of those two only, takes the last hour's runs too. `-SelfTest` holds `host/RunCopies.ps1` to its rules on scratch folders, a junction, a long path and a file in use among them, and both runners to using it. |
| `host/Invoke-LiveTierOnGuest.ps1` | **THE way the live tier runs on a test guest** (2026-10-03, §4c): ONE call builds a commit's payloads and the guest's settings on this host, waits for the guest's lease (never taking over one somebody else holds), restores the checkpoint and stages the suite, proves it TEST-READY, then - from the guest's FROZEN checkpoint, its default since Q130 (a) - runs `host/Set-GuestClockFrozen.ps1 -Verify`, stops unless it says `FROZEN`, and starts Outlook NOT elevated on the tier profile (`guest/Start-OutlookUnelevated.ps1`), or from any other checkpoint restarts the guest gracefully and runs step 9a, runs the suite at `-RunLevel Limited` with the per-run opt-in and the guest's derived filter, fetches the TRX file, the console and VSTest's logs, and on every path restores the resting checkpoint, stages the settings on it, SAVES the guest and releases the lease. The exit code is the verdict (0 pass, 1 fail, 2 build, 3 not tested, 4 refused) and `summary.txt`/`summary.json` in `.work\guest-live-runs\<run>\` say why; the suite's artifact sweep, its count-tripwire census and Outlook's crash count are verdicts too. **Every call into the guest reads the guest's UTC time and time zone first and last** (2026-11-18, stream K: a frozen guest's clock jumped two hours forward during the suite in two Q149 runs), set beside this host's clock in `guest-clock.log`; a call over which the two ran more than 60 s apart, or the zone changed, is a warning in `run.log`, `summary.txt` and `summary.json`, and changes no verdict. `-GreenCheckpoint` checkpoints a green run; `-RestOnGreen` is refused from a frozen checkpoint. **`-Kind Indexed` or `-Kind Unindexed` (2026-11-17) takes whichever guest of that kind is free once the payloads are built** - the source, or one of its clones (`host/TestbedPool.ps1`), a clone only while the host has its memory and 16 GB to spare - each lease taken in one step with reading it, so two runs never take one guest; a clone runs exactly as its source, with its source's settings, opt-in and frozen record. Only the two test guests and their clones; nothing runs on this workstation. `-SelfTest` pins its pure parts and the constants it copies, and runs on the build VM with every other self-test. `-SharedMailboxSeeds` and `-SharedMailboxName` are the two Exchange VM runs in a mailbox that is not one of the user's own accounts (2026-12-28, §4e). There every run pauses Windows' own updates and keeps the test account's mail whole for its own length, and `-UpdateWindows` is the one moment Windows is updated (2026-12-30, runbook §4.23). |
| `host/PackageFeedStore.ps1` | **The NuGet packages a revision needs, ready before a run takes a machine (2026-12-28).** Not run on its own: dot-sourced by the runners. `Get-PackageFeed` copies them from `.work\package-feeds\` of the main checkout, or stages them with `host/Publish-LiveTierPayload.ps1` - after the testbed's gate, one run a key at a time - and stores them. The key is what the commit's project, property and target files say about packages, frameworks and SDKs - not their paths or other text - with the text of its NuGet files and the SDK's version, so one set of packages is staged once (since 2026-12-29; before that a comment in a project cost a staging). Change what the staging script puts in `NuGet.zip` and raise `$PackageFeedSchema`. The record holds the archive's SHA-256, and each copy is hashed before it is used. The machine's own offline restore still decides. `host/Invoke-TestsOnBuildVm.ps1 -SelfTest` pins the key, a changed archive, a key that only begins alike and what is added to a machine's feed. |
| `host/TestbedPool.ps1` | **The pools** (2026-11-17, the maintainer: *"try to parallelize as much as possible"*): which VMs are copies of which - `OutlookAI-Build` with `OutlookAI-Build2` and `OutlookAI-Build3`, `OutlookAI-Indexed` with `OutlookAI-Indexed3`, `OutlookAI-Unindexed` with `OutlookAI-Unindexed3` (Indexed2 and Unindexed2 until the move to .NET 11, Q172) - and whether the host has the memory to start one more: a pool's first member runs whenever it is free, any other only while the host's available memory - kernel32's `GlobalMemoryStatusEx`, no WMI, since 2026-11-18; `Win32_OperatingSystem.FreePhysicalMemory` before - covers its startup memory plus 16 GB kept for the maintainer. **And how a run waits without asking Hyper-V** (2026-11-18): the queue of ticket files in `%SystemDrive%\OutlookAI-Testbed\queue\` that both runners and the clone maker wait in, first come first served per VM (`Join-TestbedQueue`, `Get-TestbedQueueTurn`), the sleep until a lock's owner file, a lease or a ticket changes or 30 s pass (`Wait-TestbedChange`, a FileSystemWatcher), and the narrow CIM queries on one kept session for what a run must ask Hyper-V - its VMs' ids once (`Get-TestbedVms`), then a VM's state (`Get-TestbedVmStateById`, `Msvm_ComputerSystem.EnabledState`) and heartbeat (`Test-TestbedHeartbeat`, `Msvm_HeartbeatComponent.OperationalStatus`) by id - never `Get-VM` or `Get-VMIntegrationService`. The live runner and the trust-removal probe ask them by the guest's name - `Get-TestbedVmId`, `Get-TestbedVmState`, `Wait-TestbedHeartbeat` - and restore a checkpoint over a guest through `Restore-TestbedCheckpoint`, which saves a running guest first. Dot-sourced by both runners, `host/New-TestbedClone.ps1`, `host/Set-GuestClockFrozen.ps1` and the idle-saver, so they cannot disagree; `host/Invoke-TestsOnBuildVm.ps1 -SelfTest` holds it to `testbed.json`'s `vmPools`. Never `OutlookAI-Exchange`. |
| `host/New-TestbedClone.ps1` | **Makes a pool's clones** (2026-11-17): the source's runner checkpoint - the build VM's base, an Outlook guest's frozen checkpoint - exported once with `Export-VMSnapshot` (its disk chain merged, its memory and clock kept), imported per clone with `Import-VM -Copy -GenerateNewId` into folders of the clone's own, renamed in the import report before it is registered, set to the testbed's VM settings and checkpointed, still saved, under the source checkpoint's name; the export deleted. Holds the source's lease while it exports - and the build runner's lock, waited for at the head of the testbed's queue (`host/TestbedPool.ps1`, since 2026-11-18; asked for every quarter second before) - and lets both go before the imports. Refuses `OutlookAI-Exchange` by name, any name `host/TestbedPool.ps1` does not list in the source's pool, a VM or folder that exists, and a drive without room for the export and every clone plus 60 GB. Dry run by default; `-Execute`. A clone keeps its source's computer name, SID, account, stores and loopback sink: none of them has a network. Prove a clone with a run that names it, then record it in `testbed.json`'s `vmPools`. `-SelfTest` pins the refusals, the paths, the checkpoint each source is cloned from and that the file never starts, stops, removes or restores a VM. |
| `guest/Set-OutlookCrashDumps.ps1` | **A full crash dump of `OUTLOOK.EXE` (and `WINWORD.EXE`), kept in `C:\OutlookAI-Q5\crash-dumps` (2026-10-04).** Windows Error Reporting's own `LocalDumps` key - `DumpType` 2 (full), `DumpCount` 10 - and the folder, Authenticated Users Modify, because Outlook runs NOT elevated; nothing installed. `-Execute` (elevated) writes them and verifies, `-Verify` says `ARMED` or `NOT-ARMED` and names what is missing (Windows Error Reporting itself disabled included), `-Prove` crashes a throwaway copy of `rundll32.exe` on `DebugBreak` - never Outlook - and waits for its full dump, run as Outlook runs (`-RunLevel Limited`). `host/Invoke-LiveTierOnGuest.ps1` runs `-Execute` at every run after the restore - its own checkout's copy, so an older commit under test is dumped too, and no checkpoint had to change - and fetches every dump into the run's `dumps\` before the guest rests; `-ProveCrashDumps` adds the proof. Runbook section 4.6. | guest |
| `guest/Set-GuestClockHold.ps1` | **Holds a frozen guest's clock for a whole run** (240 (a), 2026-12-15): turns off Windows' own hourly check of the clock against the VM's hardware clock, which follows the host's real time and jumped every run that lasted 38 to 54 minutes past its restore - `SetSystemTimeAdjustment` at the normal rate, the one call measured (runbook section 4.5c). `-Execute` (elevated: session 0 over PowerShell Direct) and reads it back, `-Verify` reads only, `-SelfTest` compiles the calls and reads the state without changing it. The live runner stages this checkout's copy and runs it after every restore of a frozen checkpoint, and runs no tests when it did not take. |
| `guest/Watch-OutlookFirstChance.ps1` | **The hunt's debugger: one full dump of `OUTLOOK.EXE` at the first first-chance access violation in `mso40uiwin32client.dll` (2026-11-18).** Two crashes in that module left no dump under armed `LocalDumps` (runbook section 4.15); a debugger is told of the access violation before any handler runs, so its dump cannot be lost in Windows Error Reporting. Windows' own debugging API through `Add-Type`, nothing installed. Attached to every `OUTLOOK.EXE` of its own session as it appears, with kill-on-exit off, so Outlook outlives it; every exception but the attach's breakpoint goes back to Outlook unhandled; it writes `OUTLOOK.EXE.<pid>.firstchance.dmp` at the hunted access violation and `OUTLOOK.EXE.<pid>.secondchance.dmp` at any second-chance exception, one of each per process, and logs what it saw. It never kills, suspends or writes to Outlook, and refuses any machine but a test guest, the Exchange VM included. Only `host/Invoke-LiveTierOnGuest.ps1 -HuntFirstChance` stages and starts it - no other run has a debugger attached. `-SelfTest` is pure: it compiles the debugger and pins its decisions. | guest |
| `host/Read-CrashDump.ps1` | **Reads a crash dump with nothing but Windows (2026-10-04).** The exception (named; for an access violation, read or write and where), the faulting module and offset, the faulting thread's stack UNWOUND by Windows' own `dbghelp.dll` (`StackWalk64`, fed the dump's memory and each module's `.pdata`) and cross-checked by a return-address scan, the C++ class of every object a register or stack slot points at (MSVC RTTI in the dump's memory), every other thread's top frames, and each faulting module's version and PDB identity. Frames are named by export where the function is exported, else module+offset - no symbols are fetched, and the Debugging Tools for Windows would need a Dependencies exception. Read-only. `host/Invoke-LiveTierOnGuest.ps1` runs it on every dump it fetches. Runbook section 4.6. | host |
| `guest/Invoke-BuildVmRun.ps1` | The guest half of a build-VM run, copied in by `host/Invoke-TestsOnBuildVm.ps1` for every run and started detached over PowerShell Direct: expands the archive, restores from the offline feed only (a missing package is `PACKAGES-MISSING`, by id, and so is one the feed has only in another version than the revision asks for, NU1603), builds Release, runs `dotnet test --filter Category!=Live` (ANDed with the request's filter in code, with a hang timeout) into a TRX file - the whole suite, since 2026-12-28, as two such runs side by side, the namespace `T3` and all the rest, a TRX file each - and beside it, below normal priority and in a second copy of the archive (`src-selftests`), every script under `Testbed\` and `Tools\` that declares `[switch] $SelfTest` - found by the syntax tree, run in Windows PowerShell 5.1, one process each - and writes `run.json`, zips the results and writes `done.txt` last. A zip that fails part-way is removed, so the host reads the results one by one instead of taking the files it got for all of them, and its log is appended through a stream shared for reading and writing, never `Add-Content`, whose handle shuts the host's reader out (both measured 2026-10-03). Every program it starts writes to a file and has a time limit; one that outlives it is stopped with its whole tree. Samples memory every 5 s into `memory.csv`. Its guard is stricter than the other guest scripts': `vmadmin` AND the computer name `OAI-BUILD` exactly. A self-test that needs the machine to itself (`$SelfTestsAlone`) waits until the suite has ended, and the zone pass comes last, alone. Makes an empty `.git` at the root of the self-tests' copy, for `host/New-LiveTestSettings.ps1 -SelfTest`. **RUN 2026-10-03 on `OutlookAI-Build`, inside the runner's runs.** `-SelfTest` pins the filter composition, the request reader, the missing-package parser, the self-test discovery, the verdict table, the guard's shape, the shared log writer and the partial zip's removal. |
| `host/AddInBuild.ps1` | **Not run on its own: dot-sourced** by the two scripts that may build the add-in (Q81 rule 2), `host/Publish-AddInPayload.ps1` and `Tools/Switch-AddInBuild.ps1`, after `guest/ScriptHelpers.ps1` (Q154, the survey's P07, 2026-11-20). The three build guards and everything around them, in one copy: guard 1's chain without `RegisterOfficeAddin` and its proof from MSBuild's own evaluation, guard 2's stand-ins for the three registry-writing VSTO tasks and their proof from the detailed build log, guard 3's snapshot of the host's registry and certificate stores and the search for a build's trace in it, the MSBuild command line - which pins `BuildingInsideVisualStudio` to false for both builds - the refusal of a path MSBuild would split, the throwaway certificate's removal from every store, and D7 (c), the stand-ins compared with Visual Studio's own VSTO targets (`-CompareInstalledTargets` of either script). It defines the values those rest on, `$PrepareForRunChain`, `$StandInTasks`, `$WatchedRegistry` and `$WatchedCertStores`; each script keeps its stand-ins' sentinel, its throwaway certificate's subject and its `-MSBuildPath`, and hands the functions its own name. `Tools/Checks/check-powershell-51.ps1` check 4 holds each function to one copy. |
| `host/Publish-AddInPayload.ps1` | Builds the Outlook add-in on the HOST from a **named commit** (a `git archive`, never the working tree), compiles the product's own `Installer.iss` around it, and stages `AddIn.zip` plus a manifest pinning every hash the guest checks - including the two contract files the add-in and the server agree through, so the guest can tell whether the add-in it installs writes the names the suite reads. **It restores first**: the add-in references `OutlookAI.Core.AddIn`, which builds only after a restore, and the payload carries `OutlookAI.Core.AddIn.dll` beside `OutlookAI.dll`. **A plain build of a VSTO add-in REGISTERS it on the machine that builds it** (`RegisterOfficeAddin` rewrites `HKCU\...\Outlook\Addins\OutlookAI` to point at the build output; `SetInclusionListEntry` writes a trust entry), so on the maintainer's workstation it would silently repoint his own Outlook. (Since Q81, 2026-09-27, `OutlookAI.csproj` itself stops that outside Visual Studio; the guards stay, because this script also builds commits from before that change.) Three guards: the registration target is taken off the chain by a global property; the three registry-writing VSTO tasks are replaced by logging stand-ins (`Override="true"`); and the host's watched keys and certificate stores are snapshotted before and after, with any trace of the build a failure. Signs with a throwaway self-signed key deleted before it exits. Version 99.99.99.0, so the add-in's updater never replaces it. **`-WithServer` (Q172, 2026-11-18)**: the installer carries the MCP server and `OutlookAI.RuntimeSetup`, the helper that puts the server's private .NET runtime in place, as a release's does - for a test of the installed product on a guest; a release publishes both anyway. **RUN 2026-09-24 on the maintainer's workstation, three times.** Run 1 refused twice over, both correctly: a `%3B`-escaped target list named one bogus target (MSB4057), and guard 3 caught the throwaway certificate left in `Cert:\CurrentUser\CA` - `New-SelfSignedCertificate` puts a copy there - which was removed and is now cleaned up by the script. Runs 2 and 3: built in 4 s with 0 warnings, both stand-ins logged, registration never scheduled, **376 host lines identical before and after**, installer 41.1 MB. `-SelfTest` 96 assertions, 0 failures, under 5.1 and 7, and each of four rules broken on purpose in a scratch copy was caught. **No guest has installed its payload yet.** |
| `guest/Install-OutlookAIAddIn.ps1` | Puts that payload on a guest and **proves the exact registry state the live tests read**, not that an installer exited 0. **Two phases since 2026-10-03 (Q100, option 3), both through `guest/Register-InteractiveTask.ps1`, at different run levels** - each refuses session 0, a running Outlook, a 32-bit shell, any machine that is not a guest, and the other phase's token. `-Phase Install` (elevated, the task's default) installs the VSTO runtime from staged media (a silent `Installer.iss` skips it), runs the product's installer `/VERYSILENT`, writes the VSTO inclusion-list entry the trust prompt would have written (key path and value names from Microsoft's Japan Office support blog, format from the entry of that shape on the host, comparison rule from the runtime's own IL), sets `VSTO_LOGALERTS=1` and records what it installed and when - and never starts Outlook, so it ends `INSTALLED-NEVER-RAN`. `-Phase FirstRun` (`-RunLevel Limited`) installs and writes nothing: it checks the add-in is installed and trusted, starts Outlook once over COM in a watchdogged child job, reads that Outlook's token and fails an elevated one, and requires `HKCU\Software\OutlookAI\Tuning` to have been written AFTER that start - and the add-in to answer a call into it. `-Execute` alone is refused; `-Verify` also reads the install record, so a state older than the last install is not `ADDIN-READY`. Mirrors `HealthReporting.ReadTuningState` down to value types (a REG_QWORD 1 is NOT managed), snapshots the index exclusion before and after, and compares the add-in's contract files with the suite's. Four verdicts; only `ADDIN-READY` exits 0. **RUN 2026-09-24 on `OAI-UNINDEXED`, payload from `04f1029`: `ADDIN-READY` at the first `-Execute`** - the VSTO runtime installed (v4R absent before, `10.0.60917` after; Office LTSC 2024 brings only v4 `10.0.60910`), the add-in wrote its tuning state 3.5 s after a COM start that took 3.2 s, and connected and answered; no dialog; index exclusion unchanged - **and again after a graceful restart**, keeping the existing trust entry and not reinstalling the runtime. Its guest `-SelfTest` died on first contact when staged at `C:\OutlookAI-Q5` (an empty repository path handed to `Join-Path`); fixed, it now skips the 30 source-reading checks there. Those runs were of the single `-Execute` the two phases replaced; **the phases have not run on a guest yet**. `-SelfTest` 168 assertions on the host under 5.1 and 7 (2026-10-03), seven of them reading the script's own syntax tree: the install phase reaches no Outlook start, the first-run phase no installer and no registry, environment or file write, and each refuses the wrong token before anything else. |
| `guest/New-TierProfile.ps1` | Creates the tier profile by importing that .prf, then reads the profile hive back and asserts whether Outlook honoured it. Modes: dry run, `-Execute`, `-Verify`, and (2026-09-24) `-SelfTest`. **RUN ON BOTH GUESTS 2026-09-15/16 AND IT WORKS** - first attempt on the second guest, from the committed scripts. Its `-Verify` had a bug worth knowing about: it read the legacy Windows Messaging Subsystem hive and so reported a WORKING route dead five times while its own dump contradicted it. Fixed. **2026-09-24:** the profile it built answered the `ImportPRF` question after the fact - set 19:54:37, gone ever since, Outlook removed it (§4b-i); `-Verify` now removes a lingering one naming the tier `.prf`, but only once the import has run; it carries the `vmadmin` guard it lacked (it writes the Setup key) and so needs `guest/OutlookMapiInterop.ps1` staged beside it; and its account check counts **mail** accounts, not every entry, and no longer fails the working `ForcePSTPath` route for having no `tier.pst`. **Later on 2026-09-24 it became the whole route rather than half of it:** the forcepst template is the default, `-Execute` writes `ForcePSTPath` (REG_EXPAND_SZ, read back) - which nothing under `Testbed/` set before; hand-run scratch did, and wiped part of the Outlook key doing it - a template naming a PST service or `DefaultStore` is refused before any write, and `-Verify` checks that the delivery store, read out of the account's own EntryID, is the one PST in the profile, under `ForcePSTPath`. Proven from `CP-02` in both orders, by the scripts alone (§1: tier first binds at the first start; corpus first left the account unbound until the next one, and `-Verify` said so). **And `-StoreSinkPassword` (2026-09-24):** with the sink up, Outlook holding no POP3 password PROMPTED at every start and never connected, so this seals one - `POP3 Password`, `0x02` plus a DPAPI blob of a NUL-terminated UTF-16LE value, the community-documented layout - into every account of the profile that polls the sink; proven by the sink's debug log (`read USER tier`, `read PASS any-value`, `Processing deletes mailbox=tier`) with no dialog left on screen, and `-Verify` now fails a sink account without one. `-SelfTest`: 55 assertions. See its banner and §5c. |
| `host/Get-ExchangeCredential.ps1` | **The Exchange VM's credential (Q108), and nothing else reads it.** Reads `live-fixtures/exchange-credentials.json` - the maintainer's, gitignored, DPAPI CurrentUser - in memory, at the moment of a sign-in: `-TotpCode` returns a fresh six-digit code (RFC 6238: HMAC-SHA1, 30 s, from .NET's own HMACSHA1) and never the secret; the default returns the account and the password as a SecureString. Refuses a URI asking for any other algorithm, digit count or period. `-SelfTest`: the RFC 4648, RFC 4226 and RFC 6238 test vectors, never a real secret. |
| `host/Invoke-ExchangeSignIn.ps1` | **Signs the Exchange VM's Outlook in** - a new profile's first account (`-Mode NewProfile -StartOutlook`) or a lapsed token (`-Mode Reauth`) - by typing the address, the password and, if asked, a TOTP code through the VM's synthetic keyboard, only after the guest half reports the focus held on the right field (§1d). Declines device registration. `-Mode Preflight`, before every live run, types nothing: it brings Defender's signatures up to date - stale ones bring back Outlook's Object Model Guard prompts, which hang a run - and reads the sign-in back. An account Outlook holds disconnected after refusing its .ost as an old copy - Office's alert, OAlerts event 300, since the running Outlook started - it names `OLD-OST`, with the set-aside as the remedy: no sign-in has lapsed, and Reauth finds no page to answer (2026-11-18). Refuses any VM but `testbed.json`'s `exchangeVm`. RUN 2026-10-03: the account added from `CP-02` in 2 min 51 s, `SIGNED-IN`, cached; the preflight 0x061100, `SIGNED-IN`. **Outlook on the web (Q161 (c), 2026-11-17):** `-Mode OwaSignIn -Account <the test account>` opens it in an InPrivate Edge window on the guest and signs in the same way - the address, the password and a TOTP code typed from the host after the guest holds the focus on the right field - and answers "Stay signed in?" with No; `-Mode OwaSignOut` signs out through Outlook on the web and closes every InPrivate window. Both refuse any account testbed.json does not record as the hub. The VM is restored to its checkpoint afterwards (Q161 (c)), and its .ost files set aside with it, as after every restore outside the runner. With `-Account` the preflight asks about that account alone; and an account Outlook adds without a sign-in page, because Windows still holds its sign-in, is taken as it is (2026-12-28). |
| `guest/Connect-ExchangeAccount.ps1` | The guest half of that sign-in, in session 1 at `-RunLevel Limited`: finds each page (Outlook's NetUI account setup through MSAA, the Microsoft sign-in's web page through UI Automation), focuses and HOLDS the one field the host types into, invokes a named control, and `-Step Verify` reads over COM whether the account is signed in and cached. Never receives, holds or writes a secret. `-Step Inspect` dumps the dialogs, never an Outlook window that can show mail. With `-Browser` (2026-11-17) every step reads the InPrivate Edge window instead of Outlook's, finds the web page's address box by its id `i0116`, and adds `-Step OpenBrowser` and `-Step SignOutBrowser`. |
---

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
| `guest/Set-AccountSignature.ps1` | Gives an account its signature through the shipped `manage_signature`. For one that exists give `-BodyHtml` and `-BodyRtf` beside `-BodyText`, or the tool refuses |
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
| `guest/Watch-OutlookFirstChance.ps1` | For the live runner's `-HuntFirstChance`: notes the C++ exceptions Outlook throws and handles itself |
| `guest/Measure-OfflineWindow.ps1` | On the Exchange VM: reads and sets how much mail the test account keeps on the PC, in the profile and through Outlook's own dialog. The runner uses it around every run (runbook section 4.23) |
| `guest/Reset-OutlookOfflineStore.ps1` | On the Exchange VM: sets the `.ost` files aside after a checkpoint was restored, has the index built again and waits for it |
| `host/Read-CrashDump.ps1` | Reads a crash dump with what Windows has: the exception, the module, the stack. The live runner runs it on every dump (runbook section 4.6) |
| `host/Invoke-ReleaseRehearsal.ps1` | The release candidate as people get it: the released version on a guest updates itself to the candidate, and more cases by name (runbook section 4.19) |
| `guest/Measure-ReleaseRehearsal.ps1` | Its half on the guest |
| `guest/RehearsalPractice.ps1` | The phases of its practice cases, loaded by the one above |
| `guest/OpenChat.cs` | Not a script: the stand-in for the AI services that those cases talk to |

**Shared by the scripts, not run on their own:**

| Script | What it holds |
| --- | --- |
| `guest/ScriptHelpers.ps1` | What the scripts of this repository share, one copy of each. A guest script that uses it needs it beside itself. A script that travels alone carries a copy marked `# travels-alone:`, and `Tools/Checks/check-powershell-51.ps1` check 4 holds every copy to this file |
| `guest/OutlookMapiInterop.ps1` | The guard that keeps the profile scripts off any other machine, the form of a PST path, and a session with the running Outlook. There is no MAPI in it |
| `guest/OutlookDialogUia.ps1` | Opens, reads and closes Outlook's own dialogs through UI Automation |
| `guest/McpStdioClient.ps1` | Starts an MCP server and talks to it over its standard input and output |
| `guest/StagedLiveTestSettings.ps1` | Reads a field of the settings a run staged on the guest |
| `host/OwnEditionModules.ps1` | Loads the running PowerShell's own copies of two modules: Windows PowerShell 5.1 started from PowerShell 7 finds 7's, and cannot use them |
| `host/AddInBuild.ps1` | The guards around a build of the add-in, for the two scripts that may build it |
| `host/PackageFeedStore.ps1` | The NuGet packages of a commit, staged once for every checkout. A change to what `host/Publish-LiveTierPayload.ps1` puts in `NuGet.zip` needs a higher `$PackageFeedSchema` |
| `host/RunCopies.ps1` | What a run leaves that its commit can make again, and how it goes (section 1c) |
| `host/Clear-RunCopies.ps1` | The same by hand. This one is run: without `-Execute` it says what would go |
| `host/TestbedMedia.ps1` | The list of install files, and the disc images |
| `host/TestbedPool.ps1` | The pools, the line that runs wait in, and the few narrow questions asked of Hyper-V |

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
until when. The `-Reason` tells a lease's owner, so renew and release with the one it was taken with. A lease that has expired,
or whose process has ended, anyone may take over. Keep a lease short and renew it: when its holder dies, the machine stays
awake until it expires.

**The backstop is a scheduled task, `OutlookAI-TestbedIdleSave`.** Every 15 minutes it saves each test machine that runs, has no
live lease and has been up for more than 10 minutes. It only ever saves: it starts, stops, restores and deletes nothing. Saving
does not harm a frozen guest, whose clock stops with it and goes on from there; a restart does (section 4c).

| Script | What it does |
| --- | --- |
| `host/Set-TestbedLease.ps1` | Takes, renews or releases a lease |
| `host/TestbedLeasePath.ps1` | Where leases stand, `%SystemDrive%\OutlookAI-Testbed\leases\`, and how one is read. Loaded by every script that needs to know, so they cannot disagree |
| `host/Invoke-TestbedIdleSave.ps1` | The saver, over every machine of every pool and the Exchange VM. `-WhatIf` says what it would save |
| `host/Invoke-TestbedIdleSave.vbs` | The task's action: starts the saver hidden. A task that starts PowerShell itself opens a console window, which takes the keyboard from whoever works at the PC |
| `host/Register-IdleSaveTask.ps1` | Registers the task, for the account that runs it, without administrator rights |
| `host/TestbedLoad.ps1` | The gate below: its limits, its measurements and its files. Its help has the reasons and what was measured |
| `host/Set-TestbedPause.ps1` | The pause switch |

**The gate.** With every build VM and guest at work, a PC with 32 logical processors was 82 to 100 % busy: everything else on it
slowed down, and every run took about twice as long. So both runners and `host/New-TestbedClone.ps1 -Execute` start only when
all of this holds, and wait otherwise:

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
`-QueueTimeoutMinutes` or `-LeaseWaitMinutes`, 480 minutes each, with exit 3: not tested. Nothing of this runs in the
background. What agents start on the PC, the builds of a run with it, runs below normal priority; the runners themselves go to
normal while they hold a machine, or each small step waits for a processor with the machine held.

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
* Memory: a build VM takes 6 GB, an Outlook guest up to 12 GB, the Exchange VM 8 GB. With 16 GB kept free and half of the
  processors for the test machines (section 5b), a PC needs at least 12 logical processors to run one Outlook guest within the
  limit: a build VM and the Exchange VM have 4, an Outlook guest 6. A machine may always start while no other is in use.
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

* the guest account's password, in `vm-credentials.json` (section 4). Any password does;
* for the Exchange VM alone, two mailboxes at Microsoft 365 and their sign-ins, which only the maintainer has: section 1d,
  "What this repository cannot hold".

**What only the maintainer's PC has, and no test machine needs:** the certificate a release is signed with, and the list of
personal data that `Tools/Checks/check-personal-data.ps1` reads (`AGENTS.md`). Without the list, a run on the build VM says so
on its first line and goes on; a release refuses.

**Nobody has tried a 32-bit Office.** Every guest has the 64-bit one, by configuration. The suite itself has to run as a 64-bit
program, because Windows Search's provider `Search.CollatorDSO` needs that; whether Office does as well is untested.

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
