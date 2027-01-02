# The measurement gate

`Tools/Checks/measurement-gate.ps1` compares performance and coverage numbers of OutlookAI with the
numbers that the same PC gave before, and fails when one has moved too far. You run it by hand;
`Tools/Publish-Release.ps1` does not.

It works by three rules:

1. **Faster fails as well as slower.** A number that gets better by itself usually means that something
   is no longer done: a sort that fails, a folder that is skipped, a filter that matches nothing.
2. **In doubt it fails.** A number that an earlier run had and this one has not fails too, and a first
   run, which has nothing to compare with, does not pass.
3. **The numbers stay on the PC they were measured on.** They say something about that PC alone, and
   this repository is public. They go into no commit and no release note.

## How to run it

1. Run the suite on the build VM. The gate reads the output that `dotnet test` gave there:

   ```powershell
   pwsh -File Testbed/host/Invoke-TestsOnBuildVm.ps1 -SkipSelfTests
   ```

2. Print the skeleton of a run file, and fill it in from a live run:

   ```powershell
   pwsh -File Tools/Checks/measurement-gate.ps1 -Template > .work/live-run.json
   ```

   What it has under `conditions` is an example: write there what the machine was. Take out the line of every number you did
   not measure, because a 0 that stays counts as measured.

3. Run the gate:

   ```powershell
   pwsh -File Tools/Checks/measurement-gate.ps1 `
       -Run .work/live-run.json `
       -Collect -TestLog .work/build-vm-runs/<run>/vm/test.out.txt `
       -Require All -Label "before the release"
   ```

   `-ProfileKind`, `-Indexed`, `-StoreSet` and the like would replace what the file says of the machine.

`-Collect` needs no Outlook, no mailbox and no network. It reads the constants out of the sources, runs
`check-pinned-constants.ps1` for its counts, and takes the numbers of the suite from `-TestLog`. Name
`test.out.txt` and not the TRX file, which has no summary line. The suite is two test runs side by side:
the gate adds the counts of `test-t3.out.txt`, which lies beside it, and takes the longer of the two
times. Of `2 m 10 s` it reads the two minutes alone.

`-Require All` demands every number of the tables below. Without it the gate compares what it gets, and a number that an
earlier run on that machine had still has to be there.

### Where the numbers of a live run come from

| Number | Where it stands |
|---|---|
| `sweep.*` | the `sweep` part of an answer of `search`: `elapsedMs`, `itemsSeen`, `foldersSwept`, `sortRefusedFolders`, `itemsBodyCapped`, and how many folders `itemCappedFolders` names. The last three are left out of the answer when there are none, and then count as 0. The two for one store need a search of each store by itself |
| `census.*` | the line of a live run that starts with `[tripwire] baseline:`, with the time at its end; folders that `fell back to counting` are 0 when it names none. The slowest store is in the lines of the single stores, which stand before it |
| `index.*` | `newestIndexedUtc` of each store in `outlook_health` (`perStore`, in its `index` part), asked many times |
| `comHost.largestFrameBytes` | `comHost.largestFrameBytes` in `outlook_health`, in its `outlook` part |
| `connect.*`, `search.indexQueryMs.median`, `storeIndexProbe.*`, `move.*`, `transport.*` | timed by hand around the call |

Three things give a wrong number that looks right:

- A search that is refused has no `sweep` part, and a search over a store that the index does not hold is
  always refused. Leave the `sweep.*` numbers out there.
- The first search after a start of the COM host pays for connecting to Outlook. Take it as
  `connect.coldSearchMs` and never as a sweep.
- Read `comHost.largestFrameBytes` after the sweep: before it, the largest message has not been sent.

## Reading the result

The gate prints every number with its **baseline**, which is the median of the last five runs in the same
scope, and its verdict. The scope is the kind of profile and the corpus, so a test machine is never
compared with a real mailbox.

| Verdict | Meaning |
|---|---|
| `OK` | within what its class allows |
| `FAIL` | beyond it |
| `NEW` | nothing to compare with |
| `MISSING` | an earlier run had it and this one has not: fails |
| `ABSENT` | no run had it, and `-Require All` asked for it: fails |
| `-` | no run had it |

| Class | Fails | Used for |
|---|---|---|
| `both` | when it moves more than the tolerance, up or down: 10 %, or what its row says | times, sizes, rates |
| `coverage` | when it falls | tests, folders, samples |
| `noIncrease` | when it rises | counts of what went wrong |
| `mustBeZero` | when it is not zero | what the code claims never happens |
| `pinned` | when it changes | constants in the sources |

| Exit code | Meaning |
|---|---|
| `0` | passed |
| `1` | a number failed |
| `2` | nothing to compare with. The run is kept. Read its values, and when they are those of a healthy program run the gate again with `-AcceptNewBaseline` |
| `3` | refused to run: a store inside a git working tree, a build server, a wrong input, an unknown number |

It fails as well when the store is indexed now and was not before, or the other way round, because those
two run different code; and when `-CorpusAnchor`, the date the corpus was made for, lies more than seven
days back, because the seven days of a sweep then hold no mail.

**Notices** do not fail: uncommitted changes, another set of stores, a collector that could not run, and a
time or size that was exactly the same in three runs and again now, which a measured time never is.

**Read the numbers yourself as well.** The gate cannot see a number that never moves because something
else is broken, such as one that a time limit holds down. At the end it names a file,
`reports\<run>.comparison.json`, with every number, the runs behind its baseline and the conditions of
each. Ask whoever reads it, a person or an agent: is there cause for alarm or a course correction?

## When a number moves for a good reason

Say why, and the gate compares that number only with the runs after it:

```powershell
pwsh -File Tools/Checks/measurement-gate.ps1 -Annotate -Metric <number> -Reason "<what moved, and the measurement that shows it is right>"
pwsh -File Tools/Checks/measurement-gate.ps1 -ResetBaseline -Reason "<why every number starts anew>"
```

It takes neither without a reason. Do not raise a tolerance for it: that hides every later change too.

## Where the numbers are kept

In `%LOCALAPPDATA%\OutlookAI\Measurements`, which the first run makes:

| File | What it holds |
|---|---|
| `history.jsonl` | one line for each run: its numbers, the commit, the PC and the conditions |
| `annotations.jsonl` | one line for each reason given |
| `reports\` | what each run printed, and its `.comparison.json` |
| `README.txt` | what the folder is |

Lines are only added. The gate stops at a line it cannot read. You can delete the folder: the next run then
has nothing to compare with.

What keeps the numbers out of the repository:

- The gate refuses a store inside a git working tree, and refuses to compare on a build server (`CI`,
  `GITHUB_ACTIONS` or `TF_BUILD` is set).
- `.gitignore` names the files it writes.
- `Tools/Checks/check-measurement-privacy.ps1`, which every release runs, fails when a tracked file is one
  of them. It also fails when the tables below and the gate do not name the same numbers, or when the
  gate no longer finds one of its constants.

## All options

| Option | What it does |
|---|---|
| `-Run <path>` | reads the numbers of a live run from a file |
| `-Collect` | gathers what needs no mailbox |
| `-TestLog <path>` | the output of `dotnet test` |
| `-Require Present\|All` | compare what there is, or demand every number. `Present` unless you say so |
| `-Tolerance <fraction>` | for the class `both`; `0.10` unless you say so |
| `-BaselineRuns <n>` | how many runs the median is taken over; `5` unless you say so |
| `-AcceptNewBaseline` | pass a run that has nothing to compare with |
| `-AllowUnknownMetrics` | take numbers the gate does not know |
| `-StrictConditions` | fail when the set of stores changed |
| `-DryRun` | compare, and keep nothing |
| `-ProfileKind production\|vm\|unknown`, `-Indexed indexed\|unindexed\|mixed\|unknown`, `-CorpusId`, `-CorpusAnchor <yyyy-MM-dd>`, `-StoreSet`, `-Notes`, `-Label` | the conditions of the run. They go before those in the run file |
| `-StoreRoot <path>`, `-RepoRoot <path>` | another store, another checkout |
| `-Show`, `-Last <n>` | print the runs that are kept |
| `-Annotate -Metric <number> -Reason <text>`, `-ResetBaseline -Reason <text>` | a new baseline, with its reason |
| `-Template`, `-ListMetrics`, `-SelfTest` | print a run file, print the numbers, check the gate itself. These three read no measurements |
| `-ReleaseNoteSummary` | print the verdict and no measured number |
| `-AllowCi` | compare on a build server all the same |

## The 66 numbers

`-SelfTest` fails when these tables and the gate do not name the same numbers, so a new one gets its row
here. `-ListMetrics` prints the gate's own list.

### New mail: the sweep (8)

| Number | Unit | Class | What it is |
|---|---|---|---|
| `sweep.wholeStore7Day.elapsedMs` | ms | both | a sweep over all stores, with a COM host that was running. It reaches back to ten minutes before the newest mail in the index, and seven days where the index has none: `gapStartUtc` in the answer says from when. Compare runs that reached back about as far |
| `sweep.wholeStore7Day.itemsSeen` | items | both | the mails it saw. When this falls and the time does not, each mail got slower |
| `sweep.perStore.elapsedMs.max` | ms | both | the slowest store: whether one store can use up the whole budget |
| `sweep.perStore.elapsedMs.total` | ms | both | all stores together. What the first number has above this is not work on a store |
| `sweep.foldersSwept` | folders | coverage | the folders it read |
| `sweep.sortRefusedFolders` | folders | mustBeZero | folders Outlook did not sort by date, of which a full one gave any mails and not the newest |
| `sweep.itemCappedFolders` | folders | both | folders with more new mail than a sweep reads |
| `sweep.itemsBodyCapped` | items | both | mails whose text was cut |

### The check on lost mail of the live tests (6)

| Number | Unit | Class | What it is |
|---|---|---|---|
| `census.elapsedMs.total` | ms | both | the whole check, over all stores |
| `census.elapsedMs.maxStore` | ms | both | the slowest store. Past five minutes the live tests refuse to start |
| `census.storesWalked` | stores | coverage | the stores it read. With fewer, every time here looks better than it is |
| `census.foldersWalked` | folders | coverage | the folders it read |
| `census.itemsWalked` | items | coverage | the items it read one by one |
| `census.foldersDegradedToCount` | folders | noIncrease | folders it wanted to read one by one and could only count |

### The index (6)

| Number | Unit | Class | What it is |
|---|---|---|---|
| `index.frontierAgeMinutes.median` | min | both, 50 % | the age of the newest mail in the index: a race between the index and the mail that comes in |
| `index.frontierAgeMinutes.p90` | min | both, 50 % | what nine in ten of those stay under. `StaleIndexNoticeMinutes` is this number |
| `index.frontierSampleCount` | samples | coverage | how many readings those two come from |
| `search.indexQueryMs.median` | ms | both | one question to the index |
| `storeIndexProbe.delegateMissMs` | ms | both, from 5 ms on | the question whether the index has a shared mailbox, when it has not |
| `storeIndexProbe.discoveryMissMs` | ms | both, from 5 ms on | the same for a mailbox looked for by its address |

### The COM host (3)

| Number | Unit | Class | What it is |
|---|---|---|---|
| `comHost.largestFrameBytes` | bytes | both | the largest message between the mail server and its COM host |
| `connect.attachAndHealthMs` | ms | both | connecting to an Outlook that runs, and one look at its health |
| `connect.coldSearchMs` | ms | both | the first search after a start of the COM host |

### Changes to a mailbox (2)

| Number | Unit | Class | What it is |
|---|---|---|---|
| `move.batch50.elapsedMs` | ms | both | moving 50 mails in one call, in the test mailbox |
| `transport.inboxArrivalSeconds` | s | both, 50 % | a mail from the test mailbox to itself. This times the mail system |

### The suite (5)

| Number | Unit | Class | What it is |
|---|---|---|---|
| `suite.testsPassed` | tests | coverage | tests that passed |
| `suite.testsTotal` | tests | coverage | tests that were found |
| `suite.testsFailed` | tests | mustBeZero | tests that failed |
| `suite.testsSkipped` | tests | noIncrease | tests that were skipped |
| `suite.durationMs` | ms | both, 35 % | how long the suite took, on a PC that does other work too |

### What `check-pinned-constants.ps1` counts (3)

| Number | Unit | Class | What it is |
|---|---|---|---|
| `invariants.pinnedConstantChecks` | checks | coverage | its checks |
| `invariants.comHostThrownTypes` | types | coverage | the kinds of error that `ComHostErrorMapper` has to know |
| `invariants.comHostFilesScanned` | files | coverage | the files in which it looked for those |

### Constants in the sources (33)

All of the class `pinned`. Each is the constant of almost the same name; [magic-numbers.md](magic-numbers.md)
says what it does and why it has its value.

- The deadlines of a call: `source.OperationDeadlineMs`, `source.ConnectDeadlineMs`,
  `source.HealthProbeDeadlineMs`, `source.HandshakeBudgetMs`, `source.ResultReturnHeadroomMs`,
  `source.MinimumDispatchDeadlineMs`, `source.MoveBatchBudgetMs`, `source.MinimumItemBudgetMs`
- The sweep: `source.SweepBudgetMs`, `source.FreshnessSweepDeadlineMs`, `source.SweepPerFolderCap`,
  `source.SweepBodyCharsCap`, `source.SweepBodyBytesBudgetMiB`
- The index: `source.SearchIndexTimeoutSeconds`, `source.HealthIndexTimeoutSeconds`,
  `source.HealthPerStoreIndexBudgetMs`, `source.StaleIndexNoticeMinutes`, `source.SearchTopCap`
- The COM host: `source.MaxFrameBytesMiB`, `source.UnresponsiveTimeoutThreshold`,
  `source.UnresponsiveCooldownMs`, `source.StartFailureBackoffThreshold`, `source.StartBackoffMs`,
  `source.AutostartCooldownMs`, `source.CleanExitGraceMs`
- Outlook: `source.StaRetryAfterMs`, `source.StaGiveUpAfterMs`, `source.RecipientResnapshotDelayMs`,
  `source.ExplorerFolderSettleDelayMs`
- The live tests: `source.CensusPerFolderLimit`, `source.CensusPerStoreItemBudget`,
  `source.CensusRepeatGrowthHeadroom`, `source.LiveInboxArrivalDeadlineSeconds`

## What it does not measure

What one call to Outlook costs, how the time of a sweep divides over folders and mails, how often a busy
Outlook was asked again, how long a build or the making of a test mailbox takes, and the memory, handles
and processes of OutlookAI. Nothing in the program reports these.
