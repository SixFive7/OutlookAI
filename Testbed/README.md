# Rebuilding the live-tier test VM

**Start here if the test machine is gone.**

This directory holds the runnable half of the testbed: parameter sets, scripts and templates
that a person with this git repository, a Windows box and an Office licence needs in order to
rebuild the machine the `Category=Live` tests run on. The reasoning half - why the machine is
shaped this way, what each guard does, what to read in a run's output - is
`Docs/live-tier-on-the-vm.md`. Read that alongside this; neither is complete on its own.

**Why this exists.** Three times in one week, material this project depended on was kept only
in a scratch directory on one machine, and that directory was cleared without warning. What was
in it was not notes: it was the corpus manifest that makes a 20,000-item synthetic corpus
verifiable and removable, the scripts that built the guest, and the parameters that every
published measurement is a statement about. The manifest was recovered on 2026-08-24 from the
guest itself, by luck rather than by design. **Nothing in here should exist only on a machine.**

**A third machine is built from here too, and it is not a live-tier guest: `OutlookAI-Build`**
(2026-10-03, Q94 and Q102). The non-live suite and every script `-SelfTest` run on it, through
`host/Invoke-TestsOnBuildVm.ps1`, and on the maintainer's workstation not at all - section 1c.

**And a fourth, `OutlookAI-Exchange`** (2026-10-03, Q108 to Q111): ONE real Microsoft 365 mailbox,
cached and indexed, where the live tests that need an Exchange profile run - the maintainer's
workstation runs no live test any more (Q116 (a), section 4d). It is the one testbed VM with
internet. Section 1d builds it; section 4e runs it, read-only until the maintainer approves its
Phase 2 write-safety design.

---

## 0. Media is a precondition — read `MEDIA.md` first

You cannot start without Windows installation media, and this machine did not have any when the
question was first asked. `Testbed/MEDIA.md` records what is needed, **where on this machine it
actually is** (`.work/media/` for Windows, `.work/office-odt/` for Office — gitignored scratch,
and the right home precisely because Downloads has been purged without warning once already), the
Office deployment settings, and the licence clocks — including the correction that matters most:
**Office's 30-day grace turned out to cost nothing.** Past grace the guest keeps working — every
COM read succeeds and a cold COM start completes in 3.7 s with no dialog — so the monthly rebuild
cadence it once justified was **retired on 2026-09-15**. Rebuilds now trigger on `corpus-verify`
refusing and before a release. The clock that actually bit was the **corpus**, not the licence.

Both are **preconditions, not artefacts**: nothing here regenerates them, `.work/` is scratch, and
a rebuilder who finds either directory empty must re-stage it before step 4.

It also carries the rule that came out of nearly getting this wrong: **never destroy a working
testbed before its replacement runs.**

## 1. The order to do things in

| # | Step | What runs it | Where |
| --- | --- | --- | --- |
| 1 | Build the answer volume | `host/New-AnswerFile.ps1` | host |
| 2 | Create the guest, attach both ISOs, boot it | `host/New-TestbedVm.ps1` | host |
| 3 | Windows installs itself - edition, disk, account, autologon, locale, power | nobody: the answer file | guest, unattended |
| 3a | **Eject both discs, THEN take the first checkpoint, then delete the answer ISO** | `host/New-TestbedVm.ps1 -Name <guest> -CompleteInstall -Execute` - run it straight after step 2; it waits for the guest's `first-logon.log` to end in its DONE line (the answer volume carries `guest/Complete-FirstLogon.ps1`, which runs from it at first logon, so it is needed until then), ejects the Windows ISO and the answer volume, takes `CP-01-WIN-CLEAN` with no disc in it, and deletes the answer ISO - which holds the guest password in clear text - once nothing on the host references it. **Order is the point:** a checkpoint taken with a disc attached references that file for as long as the checkpoint exists, so the file cannot be deleted without breaking a restore. Never take `CP-01-WIN-CLEAN` by hand. **Not yet run** - §1b says what that means | host |
| 4 | Install Office - **and do not start Outlook** | By hand - `Docs/live-tier-on-the-vm.md` §2.2-2.4 (§2.4, a second Windows account, is no longer needed), with `.work/office-odt/Testbed.xml` (`MEDIA.md`). Checkpoint here (`CP-02-OFFICE-INSTALLED`). Outlook's first start is spent on step 4c, deliberately | guest |
| 4a | **Reach session 1, and stage the guest scripts** | `host/Copy-ToGuest.ps1 -VMName <guest> -RepoRoot <the main checkout, where the credential is> -Path <scripts> -Destination C:\OutlookAI-Q5` - every guest script the steps below run, **plus `guest/OutlookMapiInterop.ps1`, `guest/Register-InteractiveTask.ps1`, `guest/ScriptHelpers.ps1` and `McpServer/OutlookAI.Core/AddIn/NativeWindows.cs`**: every writing script dot-sources the first for its `vmadmin` guard and fails loudly without it, a script that runs a program dot-sources the third for `Invoke-NativeCommand` - since 2026-09-24 that includes the second, so the two always travel together - everything that touches Outlook runs in session 1 through the second, and a script that looks at Outlook's windows compiles Core's window calls from the fourth, beside it (Q171 (c)). There was no step for this; it used to sit at 5, after steps that already needed it | host, then guest |
| 4b | Suppress Office's first-run dialogs | `guest/Set-OfficeFirstRunSuppressed.ps1 -Execute`, then `-Verify`. It also creates the `...\Office\16.0\Outlook` key that step 4c's preflight requires. It does not cover the one-time "Check out our new look" dialog at Outlook's **second** start - COM works with it on screen | guest, session 1 |
| 4b-ii | **Auto-approve Outlook's programmatic-access prompts (Q80, offline test guests only)** | `guest/Set-OutlookProgrammaticAccess.ps1 -Execute`, Outlook closed: the documented per-user Group Policy - `AdminSecurityMode` 3 and eight `PromptOOM*` values at 2, "Automatically approve". Then, once a profile with a mail account runs (after 4c), `-Verify` in session 1: it reads `Account.SmtpAddress` over COM inside a time limit, and a prompt fails it. Without this, a guest with no network has out-of-date antivirus signatures, and Outlook's Object Model Guard then stops every out-of-process read of an address, a body or a recipient on a modal Allow/Deny prompt nobody answers. **RUN 2026-09-24 on `OAI-UNINDEXED`: `NO-PROMPT`**, against a control run with the values absent that `PROMPTED` 0.7 s after the read. **On `OAI-INDEXED` the same day: `NO-PROMPT` again**, from a `RunLevel Limited` task because Outlook there runs NOT elevated - but Security Center reported the antivirus up to date at that moment, so that run proves the values and the read, not the suppression (the script's banner; runbook §4.2). **Apply it before the identity route of step 7** - on `OAI-INDEXED` rebuilt from `CP-08B` without it, the route's CaptureStore met the guard prompt about two minutes after a boot and blocked behind it, with Security Center reading "up to date" before and after (runbook §4.2b); with it, CaptureStore passed and `-Verify` read `NO-PROMPT` (`CP-12C-PROGRAMMATIC-ACCESS`) | guest, session 1 |
| 4c | **The tier profile - at Outlook's FIRST start** | `guest/New-TierProfile.ps1 -Execute` (the forcepst template is the default, and it writes `ForcePSTPath`), then **start `OUTLOOK.EXE` once, in session 1**, and let it settle (~90 s: it imports, mints `C:\OutlookAI-Tier\Outlook.pst` and binds the account to it; the POP3 password dialog appears and does not block COM), then `guest/Rename-OutlookStore.ps1 -StoreFilePath C:\OutlookAI-Tier\Outlook.pst -DisplayName tier@vm.invalid -Execute`, then - Outlook quit gracefully (4d) - `New-TierProfile.ps1 -StoreSinkPassword -Execute` (without a stored POP3 password Outlook prompts at every start and never reaches the sink, measured; step 7), then `New-TierProfile.ps1 -Verify`, which fails an account with none. Why first: the paragraph under this table | guest, session 1 |
| 4d | Restart the guest | **Quit Outlook first, gracefully, in session 1**: attach, refuse while an Inspector is open or any Outbox holds an item, release every COM reference but the Application, `Application.Quit()`, and wait for `OUTLOOK.EXE` to exit - never kill it. A modal dialog can make Outlook ignore that `Quit()` - measured 2026-09-24 with the Object Model Guard prompt CP-05 carries in its saved memory: `Quit()` returned, and Outlook was still up 240 s later. So answer any open dialog first with its harmless button - Deny on a guard prompt, Cancel on the POP3 logon prompt (whether that one also swallows `Quit()` was not tested; it is cancelled first on the same reasoning) - sent as the dialog's own `WM_COMMAND`: the guard prompt ignored a `BM_CLICK` while it was not the active window. Then `shutdown /r /t 0` from session 0, and wait for Heartbeat `OK` and `query session` showing `console ... Active`. **Never plain `shutdown /r`**: its time-out defaults to 30 s, and Microsoft documents that any time-out above 0 implies `/f`, which force-closes Outlook - the same harm as `taskkill`. Step 4e's `/PIM` needs a fresh start, and step 4f refuses while Outlook runs | guest |
| 4e | The corpus profile, with no account | Start **`OUTLOOK.EXE /PIM CorpusProfile`** in session 1 (its store, `Outlook Data File`, is minted in `C:\OutlookAI-Tier` - `ForcePSTPath` is per-user and outlives step 4c), create the directory for any named PST by hand (`Add-OutlookPstStore.ps1` refuses a missing one), `guest/Add-OutlookPstStore.ps1 -ProfileName CorpusProfile -DisplayName <name> -Path <pst> -Execute` per store, then `guest/New-OutlookProfile.ps1 -Name CorpusProfile -Store <name>=<pst> -Verify -WithOutlook`. **Not** `New-OutlookProfile.ps1 -Execute`: an account-less profile imported from a `.prf` stops on "Email Account Setup" at every start (§4b) | guest, session 1 |
| 4f | Restart, then make the corpus profile the default | `guest/Set-DefaultOutlookProfile.ps1 -Name CorpusProfile -Execute`. The tier import made `OutlookAI-Tier` the default and `/PIM` does not change it, and `guest/Build-Corpus.ps1` refuses unless the default profile has no mail account. **Step 9 and every live run need the default switched back to `OutlookAI-Tier` the same way** | guest |
| 5 | ~~Clear `ImportPRF`~~ - **automatic now; nothing to run** | Outlook removes `ImportPRF` itself within ~5 s of the start that imports it (measured 2026-09-24, three times, §4b-i). The protection no longer depends on anyone remembering a step: each `-Verify` removes a lingering value that names its own `.prf` once the import has run, and `guest/Build-Corpus.ps1` refuses to build while one is set, `-SkipPreflight` or not | - |
| 5b | **Put the add-in on the guest - BOTH guests - built from a named commit. This is the INSTALL half, elevated; its first run is step 7c.** Two live tests read state only the add-in writes on its first run, and one of them runs on the unindexed guest too. Build and stage on the host with `host/Publish-AddInPayload.ps1`, copy `AddIn.zip` and the staged `vstor_redist.exe` in, then run `guest/Install-OutlookAIAddIn.ps1 -Phase Install -Execute` **through the interactive task at its default `RunLevel Highest`** - it installs the VSTO runtime and the product's own installer silently, writes the VSTO trust entry the trust prompt would have written, and records what it installed and when. It **never starts Outlook**, so it ends `INSTALLED-NEVER-RAN`, exit 2, by design - never `ADDIN-READY`. Outlook must be closed. Do it BEFORE 7b, so the index exclusion is certified with the add-in present. `Docs/live-tier-on-the-vm.md` §2.3. **Split 2026-10-03 (Q100, option 3), and RUN in this form on `OAI-UNINDEXED` the same day** (from `CP-08`, runbook §2.3): `INSTALLED-NEVER-RAN`, exit 2, with no `OUTLOOK.EXE` started - on a fresh guest, where it installed the runtime, and again over a valid state; from a `-RunLevel Limited` task it refuses, exit 1. Until then one `-Execute` did both halves from the elevated task, so its first-run Outlook was elevated - an elevated Outlook never feeds the index, which broke the indexed guest's rule that every Outlook starts unelevated. `-Execute` without `-Phase` is refused now. What that single `-Execute` measured: **RUN 2026-09-24 on `OAI-UNINDEXED` (past 7b): `ADDIN-READY` at the first `-Execute` and again after a restart. And on `OAI-INDEXED` (past 8c): `ADDIN-READY` twice, the index exclusion state unchanged, and `-Verify` still `INDEXED` (20,048 rows) afterwards** (runbook §4.2). The same again on its Q87 rebuild, 2026-09-27: `INDEXED`, 20,059 rows, after it (runbook §4.2b, `CP-14C-ADDIN-READY`). Stage the guest script beside `guest/OutlookMapiInterop.ps1` in `C:\OutlookAI-Q5`, where the commands it and `host/Publish-AddInPayload.ps1` print look for it | host, then guest, session 1 |
| 6 | Build the server and the tools, and copy them in | `host/Publish-GuestPayload.ps1` | host |
| 7 | Install the mail sink, the dummy account and the identity account | **Sink first**, so Outlook's first send/receive finds it: `host/Get-MailSinkMedia.ps1 -Execute` stages the pinned Inbucket release on the host (`MEDIA.md`, "The mail sink"), `host/Copy-ToGuest.ps1` carries it in, then `guest/Install-MailSink.ps1 -ExpectedSha256 <hash> -Execute` registers it to start with the guest and ends by proving an SMTP-to-POP3 round trip - `SINK-READY`. Reboot and `-Verify` once more. Accounts: `guest/New-TierProfile.ps1`. **The POP3 password - MEASURED 2026-09-24 on `OAI-UNINDEXED`: the sink accepts none and any, but Outlook holding none PROMPTS and never connects**, so after the account exists, with Outlook closed: `guest/New-TierProfile.ps1 -StoreSinkPassword -Execute` - proven by the sink's debug log (`read USER tier`, `read PASS any-value`), runbook §2.7 - and again once the identity account exists (measured: its first start PROMPTS too). `SINK-READY` first time on that guest; after a graceful restart the sink started 7 s after boot. Identity account: `guest/Add-IdentityAccount.ps1`, phases in its banner - **built on both guests** (`CP-09-IDENTITY-ACCOUNT` on `OutlookAI-Indexed`, `CP-10-IDENTITY-ACCOUNT` on `OutlookAI-Unindexed`) - **but bound to the identity PST's hidden root, not an Inbox, on both** (runbook §4.1 step 6, defect 4); its `-Phase CaptureStore` now refuses that. **Rebuilt on `OutlookAI-Unindexed` 2026-09-27 with a real Inbox** - the store minted by `OUTLOOK.EXE /PIM`, the script's `-Phase Mint` and `-Phase CaptureMint` (Q87 (a); runbook §2.8b, first box, and §4.1b; checkpoint `CP-10B-IDENTITY-REAL-INBOX`). **`OutlookAI-Indexed` rebuilt on the same route from `CP-08B`, 2026-09-27** (runbook §4.2b, `CP-09C-IDENTITY-REAL-INBOX`): the same lines, every Outlook start and attach NOT elevated - and step 4b-ii applied part-way through, after its absence had blocked CaptureStore on the guard prompt (apply it before the route). The signature has a script, `guest/Set-AccountSignature.ps1` - **run on `OAI-UNINDEXED` 2026-09-24 it printed `Verified` and bound the signature to the identity PST's data-file entry instead of the account**, so that account still has no signature Outlook injects (runbook §2.8b; a product defect, fixed since). **Run again on `OAI-INDEXED` 2026-09-27 with the fixed server: `New Signature` on the account's own entry, and the product reads it back from there** - run it at Outlook's integrity level (runbook §4.2). **And on `OAI-UNINDEXED`'s minted line the same day** (server from `af56efc`, `RunLevel Limited` against an unelevated Outlook): the same result, on `00000004` and nowhere else (runbook §4.1c, `CP-11B-SIGNATURE-SDK-SUITE`). The sink on `OAI-INDEXED` too: `SINK-READY`, autostarted after a graceful restart, both accounts logging in with their stored passwords - and again on its rebuild (`CP-13C-MAIL-SINK`), where the signature also landed on the account's own entry (`CP-15C-SIGNATURE-SUITE-STAGED`) | guest |
| 7b | **Set this guest's index state, and do it BEFORE the corpus exists** | `guest/Set-OutlookIndexingDisabled.ps1`, staged with `guest/SearchCrawlScope.cs` beside it, elevated, Outlook closed. **`OutlookAI-Indexed`: `-Enable -Execute`** - puts `mapi16://{SID}/` into the crawl scope through the Crawl Scope Manager API (the documented writer; an administrator cannot write those registry keys). **`OutlookAI-Unindexed`: `-Execute`** - a user EXCLUDE rule through the same API, then the policy value. Order matters on the unindexed guest: a NON-elevated Outlook adds itself to the index within a minute of starting (see 8c), so the exclusion must be in place before one ever runs. If Outlook rows got in first, `-Execute` waits (`-PurgeMinutes`) for the indexer to purge them itself - measured 4.2 and 4.5 minutes for 20,048 rows - before it writes the policy or restarts anything, because **a restart while that purge is pending loses it** (measured: all 20,048 rows still there after a reboot); `-Execute -RebuildCatalog` discards the catalog instead. Do not restart the guest between the rule and the end of that wait. Seen on 2026-09-24: a `-Verify` whose first reading fell 74 s after boot, before the delayed-start `WSearch` was Running, said `NO-INDEXER` - each reading now re-reads the service state, but if it ever says `NO-INDEXER` within minutes of a boot, re-run it once `WSearch` is Running. | guest |
| 7c | **The add-in's first run - NOT elevated, after 7b (Q100)** | `guest/Install-OutlookAIAddIn.ps1 -Phase FirstRun -Execute` through `guest/Register-InteractiveTask.ps1 -RunLevel Limited`, Outlook closed. It refuses an elevated token; checks before anything starts that the add-in is installed, registered, trusted and the payload's build - a start without the trust entry would put the trust prompt on the console - and stops `BROKEN` with Outlook untouched if not; starts Outlook once over COM, headless, and reads that OUTLOOK.EXE's token while it holds it - an elevated one is `BROKEN`; waits for the tuning state written AFTER that start, requires the add-in connected and answering a call into it, fails on any window the run left on screen, and verifies everything `-Verify` does. `ADDIN-READY`, exit 0, is reached here and nowhere else. **Why after 7b:** the Outlook it starts is NOT elevated, and a non-elevated Outlook adds itself to the index within a minute - so on the unindexed guest the exclusion must already be in place; on the indexed guest it feeds the index, which is what that guest is for. It may leave Outlook running headless: restart with `host/Restart-Guest.ps1 -Execute` before step 8, then `guest/Set-OutlookIndexingDisabled.ps1 -Verify` (`UNINDEXED` on the one guest, unchanged on the other). Take the add-in checkpoint after `ADDIN-READY` (runbook §2.3). **RUN 2026-10-03 on `OAI-UNINDEXED`, from `CP-08` (runbook §2.3): from the default elevated task it refused, exit 1, before starting anything; from `-RunLevel Limited` it started an Outlook whose token read NOT elevated - a session-0 poller agreed: Limited, Medium integrity, `OUTLOOK.EXE -Embedding` under DcomLaunch - and the add-in loaded in it, connected and answering. But it ended `BROKEN`, exit 1: the add-in's tuning reconcile cannot finish NOT elevated, because it writes five values under `HKCU\Software\Policies`, where the user may only read - a PRODUCT defect, open in `TODO.md`. With those five values set first, as a GPO would (a control, not a step), the same command printed `ADDIN-READY`, exit 0, `-Verify` agreed, a second install read `INSTALLED-NEVER-RAN` over it, and after a restart `Set-OutlookIndexingDisabled.ps1 -Verify` still said `UNINDEXED`.** **FIXED THE SAME DAY (Q128) AND RUN AGAIN FROM `CP-08` (payload `94f115f`, runbook §2.3): `ADDIN-READY`, exit 0, in 16.6 s, with no registry step of any kind** - the add-in skips the five values it may not write, applies the other eight, always writes `LastReconcileUtc`, and lists the five in `Tuning\NeedsAdministrator`, which this step prints as a note, not a problem: neither live test reads them. They stayed listed until someone applied them - OutlookAI Settings' **Apply as administrator** through UAC, or `OutlookAI.PolicyWriter.exe` beside the add-in run elevated; after that the same step read 13 of 13 and nothing needing an administrator. On both guests as they stand the add-in was installed by the single `-Execute` of before, whose elevated Outlook could write those values, and `-Verify` still reads it as it did. **Since Q145 (a) (2026-11-17) the add-in writes no policy value at all and has no helper and no Apply as administrator: it writes the Cached Mode values as the user's own settings, leaves alone one a policy sets, and a build that has it lists nothing as needing an administrator - run on a guest on 2026-11-18 from `CP-08` (runbook §2.3, the last record): `ADDIN-READY` three times in a row, the walk 11 of the 11, nothing listed** | guest, session 1 |
| 8 | Build the corpus. **On `OutlookAI-Indexed` at 160,000 items, 2026-10-03** (runbook §4.2d, `CP-17C-CORPUS-160K`): a NEW store, `Corpus A`, created empty in the corpus profile and attached by path to the tier profile while still empty (`guest/Add-OutlookPstStore.ps1`, both profiles, every Outlook NOT elevated), the old corpus's manifest moved aside first, then built - 1 h 21 min at 33.0 items/s, both censuses clean, every item in the index | `guest/Build-Corpus.ps1 -Store 'Corpus A' -CorpusId vm-indexed -Seed 7777 -Anchor 2026-10-03 -Count 160000 -Manifest C:\OutlookAI-Q5\corpus-vm-indexed.jsonl -Execute`, through `guest/Register-InteractiveTask.ps1 -RunLevel Limited` with a `-TimeoutSeconds` the build fits in | guest, session 1 |
| 8a | **Build the fixture populations** into the hub, the bystander and - once it exists - the identity store: small, tagged, deterministic, and what the hub and index tests read | `OutlookAI.RemediationTools corpus-build --population hub\|bystander\|identity`, in the corpus profile, with every such store attached to BOTH profiles while it is still empty - `Docs/live-tier-on-the-vm.md` §3b has the order and the commands, and the hub is rebuilt before every run. **FIRST RUN, `OutlookAI-Unindexed` 2026-09-24: NOT CLEAN** (runbook §4.1, step 6; checkpoint `CP-11-POPULATIONS-BUILT-WITH-FAULTS`). The hub - the tier profile's own default store - built right: 56 items in its real folders. But every build exited 1, because no received item carries a resolved owner recipient; a PST attached with `AddStoreEx` has no Inbox or Sent Items, so the bystander's and identity store's "Inbox" items went into the PST's hidden root; and failed probe rungs left 12 items in the account-less profile's DEFAULT store (Corpus B's Drafts), which no `--allow-store` named. **Fixed host-side later the same day, generator v2:** the owner is added as a bare address the resolver accepts, and the enrichment probe addresses its item to the owner; a folder the store lacks, or has only invisibly, gets a visible stand-in (`OutlookAI-Corpus-Folder-<id>`) and the placement probe refuses an invisible target; a store that is not the profile's default is probed only with the rung whose item is never unsent and stays there (`PostAsNote`; `InPlaceReceived` was retired 2026-09-27, measured filing its first save in the default store), every first save is checked for the store it landed in and deleted there, and every other store is swept of the corpus's probe items before and after the probes and after teardown; no lookup creates a folder. **v2 PROBED ON `OutlookAI-Unindexed` 2026-09-27, NOT BUILT** (runbook §4.1a; checkpoint `CP-14A-POPULATIONS-V2-PROBED`): placement, dates and enrichment verified on the hub and the bystander; the undated items refused on both - an appointment, a contact or a task saved into a PST carries a delivery time, and Outlook refuses to remove it. **Decided 2026-10-03 (Q98 (a)): the populations are built without their undated items** (runbook §3b) - and **BUILT ON `OutlookAI-Unindexed` the same day** (runbook §4.1d; checkpoint `CP-12B-POPULATIONS-V2`): hub 56, bystander 300, identity 8, the last into the minted store's real Inbox - each probed, built, censused and read back clean, with no probe item found in any other store and Corpus B untouched; then the hub rebuilt twice by `guest/Reset-HubPopulation.ps1` (step 9a). **And on `OutlookAI-Indexed` the same morning, WITH undated contacts** (Q98 (f), decided on the maintainer's behalf: the index leaves a contact undated and dates an appointment or a task; runbook §3b and §4.2c; checkpoint `CP-16C-POPULATIONS-V2`): `--undated-contacts`, hub 68 (56 + 12 contacts), bystander 342 (300 + 42), identity 8 - every Outlook start and attach NOT elevated; each probed, built, censused and read back clean, and `corpus-indexed` found every item in the index, the 54 contacts with no received date | guest, session 1 |
| 8b | **Make the guest able to RUN the suite at all** - it has no .NET, no git and no clone. Stage on the host, then install: `host/Publish-LiveTierPayload.ps1` then `guest/Install-DotnetSdk.ps1`. The SDK alone is not enough; the source and an offline NuGet feed travel with it. **`TEST-READY` on `OutlookAI-Unindexed` too, 2026-09-24** (runbook §4.1 step 7, `CP-12-SDK-TEST-READY`): 2,794 tests discovered, 17 run, 148 s end to end, and again from a new session - and the guest-built test assembly's `McpServerExePath` names a server exe that exists, so the T3 path question needs nothing more. **Re-staged on `OutlookAI-Indexed` from `4e23866`, 2026-09-27** (`CP-15-SIGNATURE-SUITE-STAGED`): a fresh `src` has no `NuGet.config` - only `-Execute` writes it, and `-Verify` alone stops at `SDK-ONLY` - so `-Execute` (the SDK already there, the installer skipped) and then `-Verify`: `TEST-READY` twice, 3,041 tests discovered. **Staged on `OutlookAI-Unindexed`'s minted line from `af56efc`, 2026-09-27** (`CP-11B-SIGNATURE-SDK-SUITE`, runbook §4.1c): the archives expanded first, then `-Execute` installed the SDK (40 s) and wrote `NuGet.config`, and `-Verify` from a new session: `TEST-READY` twice, 3,105 tests discovered. And from `af56efc` on `OutlookAI-Indexed`'s Q87 rebuild (`CP-15C-SIGNATURE-SUITE-STAGED`, runbook §4.2b), the old `src` and feed moved aside first rather than overlaid: `TEST-READY` twice, 3,105 discovered | host, then guest |
| 8c | **Crawl the stores into the index (`OutlookAI-Indexed` only)** | Outlook must be RUNNING and **NOT ELEVATED** for the index to move: `guest/Start-OutlookUnelevated.ps1 -Profile CorpusProfile`, then `guest/Set-OutlookIndexingDisabled.ps1 -Verify -SettleMinutes 1 -WaitMinutes 30 -MinimumOutlookRows 20000` until it says `INDEXED` (it waits the crawl out and says when it finished); `host/Restart-Guest.ps1 -Execute`; the same with `-Profile OutlookAI-Tier` for the tier and identity stores; then `host/Restart-Guest.ps1 -Execute -CancelLogonPrompt`, and checkpoint (`CP-10-INDEXED` on the current guest). **Measured 2026-09-24: the 20,000-item corpus is fully crawled 7.6 to 9.6 minutes after Outlook starts (four runs); the tier profile's two small stores in under three more.** Measured again 2026-09-27 on the Q87 rebuild (runbook §4.2b, `CP-10C-INDEXED`): the step-7 Outlooks, NOT elevated, had already put the scope in and pushed the tier and identity stores; `-Enable -Execute` wrote the policy and re-asserted the rule, and the corpus profile's start took the index to 20,059 rows, `INDEXED` 12.5 min after it. Elevated does not work, and that is the whole story of why this guest was never indexed: `guest/Register-InteractiveTask.ps1` ran everything at `RunLevel Highest` - still its default; `-RunLevel Limited` since 2026-09-24 - and an ELEVATED Outlook never touches Windows Search (`Docs/live-tier-on-the-vm.md` section 8 item 22). **And the 160,000-item Corpus A, 2026-10-03** (runbook §4.2d): the corpus profile's unelevated Outlook pushed every item into the index as the build wrote it - 53,932 of about 65,000 at 10:10, the catalog idle with nothing queued fifteen minutes after the last - and `-Verify -MinimumOutlookRows 180000` said `INDEXED`, 180,518 rows, `Corpus A` 160,006, once its row count had a timeout of its own (`guest/Set-OutlookIndexingDisabled.ps1`'s row). Mounted in both profiles, the store kept ONE index scope | guest, session 0 driving session 1 |
| 9 | Write the live-test settings file | **render it, do not write it by hand**: read the guest's store names over COM into its `liveTestSettings` section of `testbed.json` - the watched list, and on the indexed guest the INDEXED list in the order hub, bystander, corpus - then `host/New-LiveTestSettings.ps1 -VMName <guest>`, then the `host/Copy-ToGuest.ps1` line it prints. It refuses while any value is still a placeholder, naming each. `probeTerm` and three of `subjectOnlyProbe`'s fields are already filled in: they are the population generator's own constants. Read §3b first, or the tier refuses to start. **Done for `OutlookAI-Unindexed`, 2026-09-24** (§4.1 step 8, `CP-13-LIVE-SETTINGS`): three watched stores, one bystander, no index, no corpus, the sink on loopback - **and again on its minted line, 2026-10-03** (§4.1d, `CP-12B-POPULATIONS-V2`), the same three names read in the tier profile first, SHA-256 `7AC0A324...` on host and guest. **Done for `OutlookAI-Indexed`, 2026-10-03** (§4.2c, `CP-16C-POPULATIONS-V2`): the three names read in its tier profile, the indexed list hub then bystander - **and no corpus**: its tier profile does not mount Corpus A, which is also below the 160,000 items the renderer requires, so the corpus block is null until that corpus is built (TODO.md); SHA-256 `BBC18D92...` on host and guest. **And again the same morning, WITH the corpus** (§4.2d, `CP-17C-CORPUS-160K`): the 160,000-item `Corpus A` read in the tier profile (4 stores), last in the indexed list, a declared bystander, and the corpus block from its manifest's header; SHA-256 `9674ED3E...` on host and guest - **then restaged that day with the freshness windows 30 and 60 only** (decided on the maintainer's behalf: no live test asks that corpus a 7-day question, and the 7-day window made the tier refuse a week after each rebuild), rendered from `23c7527`, SHA-256 `688FDB99...` on host and guest, `corpus-verify` OK - fresh until 2026-11-01 23:59 UTC | host, then guest |
| 9a | **Before EVERY live run: rebuild the hub population** against now - **except on a FROZEN guest** (Q130 (a), both Outlook guests once merged; §4c): there every run restores the frozen checkpoint, which holds the hub as it was built, and 9a is how a NEW frozen checkpoint's hub is made - then `host/Restart-Guest.ps1 -Execute` to close Outlook, an ordinary running checkpoint, and `host/Set-GuestClockFrozen.ps1 -VMName <guest> -FromCheckpoint <it> -NewCheckpoint <name> -Execute`, recorded in `testbed.json` `frozenClocks` (runbook §4.5) | `guest/Reset-HubPopulation.ps1 -Execute`, through `guest/Register-InteractiveTask.ps1 -TimeoutSeconds 3600`, straight after a graceful guest restart (`host/Restart-Guest.ps1 -Execute`) - it ends by printing this guest's opt-in value and filter for step 9b, and how many minutes the frontier test has left. Decided 2026-09-24; the frontier test fails on a hub it did not rebuild (runbook §4). Needs step 9's settings, whose `hubPopulationManifestPath` it reads. **First run on a guest 2026-10-03, `OutlookAI-Unindexed`, twice** (runbook §4.1d): teardown to `0 corpus item(s) remaining`, 56 of 56 built, censused and read back, the quit 2 s, Outlook back on the tier profile NOT elevated, 110 minutes of margin. Each teardown leaves the hub's two emptied subfolders in its Deleted Items (runbook §3b item 7). **And on `OutlookAI-Indexed` the same morning, at `-RunLevel Limited`** - which that guest requires: the script refuses to `-Execute` elevated where the hub is indexed (runbook §3b) - with the hub's undated contacts kept (`--undated-contacts` on every verb, read off the manifest), the index wait `68 of 68 ... 12 with no received date` at its first ask, 110 minutes of margin (runbook §4.2c); and again with the 160,000-item corpus mounted (§4.2d): the same, the index taking the hub in 16 s, 532 s in all | guest, session 1 |
| 9b | **Run the tier - and opt in, for that run and this machine** | On a frozen guest, only after `host/Set-GuestClockFrozen.ps1 -VMName <guest> -Verify` said `FROZEN` (§4c). Through `guest/Register-InteractiveTask.ps1` **at `-RunLevel Limited`** (NOT elevated - §4c says why), with `$env:OUTLOOKAI_LIVE_OPT_IN` set to THIS guest's computer name inside the script it runs, right before `dotnet test`. Without it every live test refuses at its fixture and nothing touches Outlook. The exact lines are in §4c; the filter is the runbook's (`Docs/live-tier-on-the-vm.md` §4) | guest, session 1 |
| 10 | Take the measurements | `guest/Invoke-GuestMeasure.ps1`, `guest/Measure-SweepCost.ps1` | guest, session 1 |
| 11 | Get the results out | `host/Copy-FromGuest.ps1` | host |

Every script takes `-WhatIf`-style caution seriously: the ones that write take an explicit
`-Execute`, and print what they would do without it.

**Why the tier profile comes first - both orders were run from `CP-02`, 2026-09-24, on
`OAI-UNINDEXED`.** Until then this table put the corpus profile first; the guests were in fact
built tier-first, and only one of the two orders works as written:

- **Tier first (steps 4b-4f as above): every step passed as written.** The import at Outlook's
  first-ever start bound the account in that same start - COM read `DeliveryStore` as the minted
  `C:\OutlookAI-Tier\Outlook.pst`, Drafts resolving - and every `-Verify` passed, the corpus
  profile's included, with its `-Store` naming only the store it was asked to add.
- **Corpus first: three things went wrong, none of them loudly until a `-Verify` ran.** (1) `/PIM`
  on a machine with no profile at all also made an empty profile called `Outlook` - and made
  *that* the default. It cannot be scripted away: deleting a profile has no free route. (2) The
  corpus profile's `/PIM` store landed in `Documents\Outlook Files`, and
  `New-OutlookProfile.ps1 -Verify` failed on it as a stray unless its `-Store` named that store
  too. (3) The tier import happened at Outlook's **second** start - the one that shows the
  one-time "Check out our new look" dialog - and the POP3 account came up **unbound** (`DeliveryStore`
  NULL, `New-TierProfile.ps1 -Verify` failing on it). It bound at the next start, with nothing
  else changed. Whether the dialog is the cause is inferred from one run of each order; that the
  binding waits for a later start is measured.

**If a rebuild cannot give the tier import Outlook's first start** - a guest where Outlook has
already run - restart after the import, start Outlook once more, and re-run
`New-TierProfile.ps1 -Verify`: it fails, by name, until the account is bound.

**Restarting a guest, at any step: `host/Restart-Guest.ps1 -VMName <guest> -Execute`, and nothing
else.** Not `shutdown /r /t 5` - Microsoft documents that any timeout above 0 implies `/f`, so that
command force-closes Outlook with its PSTs open - as near to the `taskkill` that mailbox-safety
rule 7 forbids as makes no difference. Most guest restarts on record before 2026-09-24 were that
command or the same with a longer timeout (the earlier rounds' scratch scripts). The
script quits Outlook gracefully first (and refuses - never forces - when it cannot), restarts with
no `/f`, and returns only once the console session is Active again; with the tier profile running,
add `-CancelLogonPrompt` for its POP3 logon prompt. Hold a lease around it (section 5b).

---

## 1b. Steps 1 to 3 need nobody: the Windows install is unattended

**Three commands and a wait.** Per guest:

    pwsh -File Testbed/host/New-AnswerFile.ps1 -VMName OutlookAI-Indexed
    pwsh -File Testbed/host/New-TestbedVm.ps1  -Name OutlookAI-Indexed `
        -IsoPath      .work\media\Win11_25H2_EnglishInternational_x64_v2.iso `
        -AnswerIsoPath .work\testbed-answer\OutlookAI-Indexed\OutlookAI-Indexed-unattend.iso `
        -Execute -Start
    pwsh -File Testbed/host/New-TestbedVm.ps1  -Name OutlookAI-Indexed -CompleteInstall -Execute

The first builds a small ISO carrying `autounattend.xml` and the first-logon script. The second
creates a Generation 2 VM with Secure Boot and a vTPM, attaches the Windows ISO and the answer
volume as two DVD drives, and boots it. The third waits for the first logon to finish - about
seven minutes on the 2026-09-15 build - then ejects both discs, takes `CP-01-WIN-CLEAN` with no
disc in it, and deletes the answer ISO (step 3a; the password paragraph below says why in that
order). Run it with `-RepoRoot <the main checkout>` from a worktree: it reads the first-logon log
over PowerShell Direct, with the credential that lives only there. **The third has not run yet** -
it was written 2026-09-24 by an agent forbidden to touch Hyper-V, and only its `-SelfTest` (28
assertions, both shells) has executed; run it without `-Execute` first, which reads and reports and
changes nothing. Nothing else is typed. Do it twice, with the two names,
and both guests come up identically - which is the point: a difference between the indexed and
unindexed guests should come from the store layout, never from someone having answered an
installer differently on a Tuesday.

**What the answer file sets, and why those values.** The guests must match the maintainer's own
machine, because that configuration is where most of the userbase sits and is therefore what the
live tier should be testing against. The measured host survey is in `MEDIA.md`; the short version:

| Setting | Value | Set by |
| --- | --- | --- |
| Edition | Windows 11 Pro, from the multi-edition ISO, no product key | answer file, `/IMAGE/NAME` |
| Disk | GPT: 260 MB EFI, 16 MB MSR, Windows fills the rest, disk 0 wiped | answer file |
| Setup UI and display language | en-GB | answer file |
| System locale (non-Unicode) | en-US | answer file, re-asserted at first logon |
| User locale / formats | nl-NL - so `25-8-2026` and `4.000,50` | answer file, re-asserted at first logon |
| Time zone | `W. Europe Standard Time` - the build VM is set to UTC afterwards (§1c, Q126 (a)) | answer file |
| Keyboard | `00020409`, United States-International, on every language | answer file, forced at first logon |
| Preferred languages | **en-NL then nl-NL** | first-logon script only - see below |
| Home location | Netherlands, GeoId 176 | first-logon script |
| Account | one local administrator, from the gitignored credential | answer file |
| Autologon | on, 999 logons | answer file |
| Sleep, hibernate, fast startup, screen saver | all off | first-logon script |

**The one thing an answer file cannot say.** `en-NL` (English, Netherlands) is a *transient*
language: Windows allocates its LCID out of the `0x2000` block at runtime, so there is no
constant to write down and no way to name it in XML. `guest/Complete-FirstLogon.ps1` therefore
sets the final language list with `Set-WinUserLanguageList` after the account exists, and rewrites
each entry's keyboard to `00020409` while keeping whatever LCID Windows assigned. It logs
everything it did, and then reads every setting back, to `C:\Windows\Setup\first-logon.log` on the
guest. **Read that file before trusting a guest** - diff it against the table in `MEDIA.md`.
**Since 2026-09-24 it refuses to run anywhere but a guest** - logged on as `vmadmin` AND named
`OAI-*`, the answer file's own account and naming convention - and it checks before it opens that
log, so **a guest with no `first-logon.log` at all is one where it refused**, or - less likely - died
before its first line (if the script is on no drive, the answer file's command writes a log saying
so instead). Run it by hand there to read which.
A guest built outside the convention - `New-AnswerFile.ps1 -ComputerName` without the `OAI-`
prefix, or a VM name not starting `OutlookAI-` - refuses at first logon by design.

**No Windows 11 requirement is bypassed.** There is deliberately no `LabConfig`,
`BypassTPMCheck`, `BypassSecureBootCheck` or `BypassRAMCheck` anywhere. A Generation 2 Hyper-V VM
with a vTPM and Secure Boot on satisfies Windows 11 natively, and a guest built by switching those
checks off is not the machine the userbase runs.

**What the generator needs.** A gitignored `vm-credentials.json` (§4 - the same file everything
else uses, loaded through the same `host/Get-GuestCredential.ps1`), and something to build an ISO
with. **The credential's `vmName` is now empty, and that is a setting rather than an omission** -
see §4a. The loader refuses a credential whose `vmName` names a *different* VM, so a pinned file
would refuse two of the three guests; the check only fires when the field has a value, and with
one shared account there is no wrong machine for it to protect against. It prefers `oscdimg.exe` from the Windows ADK's Deployment Tools and falls back to the
IMAPI2FS COM object that ships with Windows, so a machine with no ADK can still build the volume.
If neither works it says which is missing and writes nothing; it never leaves half an ISO, because
a broken answer volume looks exactly like an ordinary interactive Setup and tells you nothing.

**Rebuilding after a change.** Edit `guest/autounattend.template.xml` or
`guest/Complete-FirstLogon.ps1`, re-run `host/New-AnswerFile.ps1`, and create the VM again. The
generated ISO is disposable; the template is the record. `New-AnswerFile.ps1` refuses to replace an
ISO that is still there - on this route one survives only an unfinished build or a guest whose
checkpoints reference it - so pass `-Replace` once nothing does, or build elsewhere with `-OutDir`.

**The credential never lands in this repository.** The committed template carries placeholder
tokens where the password goes. The generator substitutes them and writes only into gitignored
`.work/`; it refuses an output path under `Testbed/`, and refuses any path inside the repository
that is not under `.work/`. `Tools/Checks/check-testbed-references.ps1` check 7 fails the build
if the template ever stops holding placeholders, or if a filled `autounattend.xml` is ever
tracked. **The generated ISO holds the password in clear text** - it is in scratch, keep it there,
and let step 3a delete it: `New-TestbedVm.ps1 -CompleteInstall` removes it once Windows setup has
consumed it, AFTER both discs are out and `CP-01-WIN-CLEAN` is taken without them. Not by hand, and
not before: a checkpoint taken with the disc attached references the ISO, and a restore of that
checkpoint needs the file back.

**DO NOT DELETE THE TWO ANSWER ISOs ALREADY IN `.work/testbed-answer/`** -
`OutlookAI-Indexed-unattend.iso` and `OutlookAI-Unindexed-unattend.iso`, built 2026-09-15. Those two
guests were built before step 3a existed: each one's `CP-01-WIN-CLEAN` was taken with its answer
disc attached and references the file (read off both guests by the coordinator 2026-09-24; the
change that wrote this paragraph did not touch a VM), so deleting either breaks a restore of that
checkpoint, and of any later one taken with the disc still in. They stay, password and all, until
the from-scratch rebuild replaces those two VMs. Until then `-CompleteInstall` is written to refuse
on those guests without changing anything (its first check; like the rest of it, never yet run
against a VM), and `New-AnswerFile.ps1` refuses to replace either ISO unless told `-Replace`. Once the guest an ISO belongs to has been deleted, with its checkpoints, nothing
references the file and it can go: a successor built under the same name replaces it (`-Replace`)
and its own step 3a deletes what replaced it, and one built under another name leaves it for you to
delete then.

**One keystroke this cannot avoid, and what is done about it.** Microsoft's retail ISO boots
through a loader that prints "Press any key to boot from CD or DVD" and gives up after a few
seconds; that prompt is inside the ISO, so no VM setting removes it. `-Start` types at the guest's
synthetic keyboard over WMI (`Msvm_Keyboard`) for the first few seconds - no window, no focus
change. If that route is blocked on a host, press a key in the console once; everything after it
is unattended either way.

---

## 1c. The third machine: `OutlookAI-Build`, where the non-live tests run

**Not a live-tier guest.** Decided by the maintainer 2026-10-03: *"Move everything (except for the
exchange tests because I do not have exchange in the vms) to the VMs"* (Q94), onto a small
dedicated build-and-test VM rather than the two Outlook guests, which are often busy for hours,
or GitHub CI alone (Q102 (b)). So the non-live suite and every script `-SelfTest` run on
`OutlookAI-Build` (computer name `OAI-BUILD`), through `host/Invoke-TestsOnBuildVm.ps1`, and never on
the maintainer's workstation - `AGENTS.md` has the rule and what stays on the workstation. The VM
holds Windows, the .NET SDK and an offline NuGet feed: **no Office** (none of the 3,005 non-live
tests needs it - Q94's research, decision D3 of `Docs/overnight-review-2026-10-03.md`), no
mailbox, no mail sink, **no network**. It has no section under `testbed.json`'s `liveTestSettings`;
its record is `testbed.json`'s `buildVm` block, and its build-out is the runbook's §4.3.

**It runs in UTC** - decided by the maintainer 2026-10-03 (Q126 (a)), replacing D4's W. Europe
Standard Time, which the workstation and the two Outlook guests keep. GitHub's UTC runner, which
found Q95's zone bug, went with CI the same day, so this VM is now the one place the suite meets a
zone other than the workstation's: **a failure here that W. Europe would not show is a time-zone
bug until shown otherwise** - fix it with a T1 test that pins it in both zones, never by moving the
VM back. The zone lives in the base checkpoint (B9 below), and the runner refuses a
guest that reads any other zone than `testbed.json`'s `buildVm.timeZone`; its summary's `machine`
line prints the zone every run had.

**The tests that can read the machine's zone run a second time, in W. Europe Standard Time** - the
zone pass, decided by the maintainer 2026-10-11 (Q144). In UTC the machine's zone and UTC are one
zone, so a test that builds a local time and compares it with a UTC one proves only that they are
equal. Such a test carries `[Trait("TimeZone", "Machine")]`. After the suite, the guest script
switches the VM to W. Europe Standard Time, asks a new process which zone it sees, runs
`Category!=Live&TimeZone=Machine` (ANDed with `-Filter`, like the suite) into `vm\trx\zone.trx`,
and switches back in a `finally`, checked the same way, before the self-tests. Every run does it
but a `-SkipSuite` one, on the base checkpoint - no second checkpoint. Its `zone pass` line in
`summary.txt` gives its counts and the zone a new process read in it and after it, `summary.json`
has a `zonePass` object, a test that fails only there is listed under `FAILED IN THE ZONE PASS`, and
the exit code covers both passes. A pass that selects no test is no failure: a revision from before
Q144 marks none, and a narrow `-Filter` may select none of the marked tests. What makes the marks
complete is `T1/TimeZoneMarkerTests`, which fails a test that can read the machine's zone and
carries none: it walks the compiled code of the whole solution from every non-live test, and
`T1/MachineZoneReads.cs` says how and what it cannot see. On 2026-11-17 it found 323 of 2,676 test
methods, in 39 classes - 145 of them only through a product conversion that reads the zone for a
local time alone. AGENTS.md has the rule for them: rewrite a marked test to set its own zone when
you next touch it, and drop its mark once the check no longer finds it.

**Using it** - from any checkout or worktree, Windows PowerShell 5.1 or PowerShell 7:

    pwsh -File Testbed/host/Invoke-TestsOnBuildVm.ps1                  # this checkout's HEAD: the suite and every self-test
    pwsh -File Testbed/host/Invoke-TestsOnBuildVm.ps1 origin/master    # any commit, branch or tag
    pwsh -File Testbed/host/Invoke-TestsOnBuildVm.ps1 -Filter 'FullyQualifiedName~T1.SweepSortWiringTests' -SkipSelfTests
    pwsh -File Testbed/host/Invoke-TestsOnBuildVm.ps1 -SkipSuite -SelfTestInclude 'Testbed/host/*'

It tests a COMMIT - a HEAD with uncommitted changes is tested as committed, and the run says how
many it left out - so commit first; a work-in-progress commit is fine. The exit code is the
verdict: 0 pass; 1 a test or self-test failed - in the suite or the zone pass - the suite or the
zone pass hung, or the filter selected nothing;
2 the revision does not restore or build; 3 no result came back (the VM, the lock, a time limit)
and nothing was tested - a run whose `run.json` and TRX file came back is judged by them, whatever
went wrong on this side; 4 refused. Everything lands in `.work\build-vm-runs\<run>\` of the
checkout it ran from: `summary.txt`, `summary.json`, `vm\trx\suite.trx`, for the whole suite also
`vm\trx\t3\suite-t3.trx` with its other half (2026-12-28), `vm\trx\zone.trx`,
`vm\run.log` and every build, test and self-test log.

**What a run leaves on this host, on both runners** (2026-12-26; `host/RunCopies.ps1` has the rules and
their reasons). A run that passed removes its copies of what the commit can make again - here `Source.zip`
and, when packages were staged, the `feed\` zips - and its summary's `disk` line says how much that freed.
A run that failed or was not tested keeps everything, and the next run of either runner, in any checkout of
the repository (since 2026-12-28; until then only its own), clears its copies once it ended 60 minutes ago
or more, together with what a passed run had to leave because it was in use. Each run holds `run.lock` in
its folder open while it goes, so a run that was stopped, and wrote no summary, is told from one that still
goes. A build tree goes only when it holds nothing but the commit and what a build made in it. The logs,
results, summaries, screenshots and crash dumps are never cleared. `host/Clear-RunCopies.ps1` does the same
by hand, for every checkout or for one.

**A full run took 4 min 05 s** on 2026-10-03 (`e4b00fa`: 3,005 of
3,005 passed, 18 of 18 self-tests): 9 s to restore and resume the VM, 2 s to stage, in the VM 2 s
expanding, 2 s restoring, 29 s building, 2 min 18 s testing and 44 s of self-tests, then 1 s
fetching and 8 s restoring it again. Master at `3e7b861` the same night: 3,346 of 3,346 in
3 min 50 s. Callers queue - one run at a time - so call it in the background or with a timeout of
20 minutes or more; it prints who holds the VM while it waits. Since 2026-11-18 a run that waits
asks Hyper-V nothing (`host/TestbedPool.ps1`): it holds a ticket in `%SystemDrive%\OutlookAI-Testbed\queue\`,
first come first served, tells a free VM from its lock and lease files, and sleeps until one of those
or a ticket changes, or 30 s pass - on 2026-11-18 eighteen runners asked `Get-VM` every 5 s, 32 WMI
operations a second served by vmms and the WMI service (runbook section 4.10). It also waits,
holding nothing, while the testbed's pause switch is on or the host's processors are 70 % busy or
more with work at normal priority or above (section 5b), and every run's first look at the load takes 30 s. The runbook's §4.3 records each
verdict proved on it: a failing test, a compile error, a missing package, two callers at once, a
lease held by hand, a caller killed part-way, whose VM its janitor saved 22 s later - and a run
whose log, and one whose results, something else held: FAIL, as the tests said, where the runner
before the fix said INFRA (rows 21 to 25). Where
the runner keeps its own state: `%SystemDrive%\OutlookAI-Testbed\build-vm\` - `runner.lock`,
`runner.owner.json` while a run holds it - for `OutlookAI-Build`; each clone has its own pair,
`runner.<vm>.lock` and `runner.<vm>.owner.json` - `runs.log` (a start and an end line per run, naming
the VM since 2026-11-17) and `janitor.log`.

**The build pool (2026-11-17).** Eight agents were queueing on this one VM, and the maintainer asked
for as much parallel work as the host allows, extra VMs included. So `OutlookAI-Build` has CLONES,
`OutlookAI-Build2` and `OutlookAI-Build3`, made by `host/New-TestbedClone.ps1`: its base checkpoint
exported once and imported as copies with new ids, each resting on a checkpoint of the same name, with
the same computer name (`OAI-BUILD`), account, SDK and feed - so every member gives a commit the same
run. `host/TestbedPool.ps1` lists them; the runner takes whichever is free, one run per VM, and prints
which in its summary (`vm`), so three agents' runs go at once. Any member starts only within the gate's
memory budget (section 5b), so the maintainer's own work keeps its memory; `-VMName OutlookAI-Build2` pins
one member. Budget, measured: 27.5 GB of disk a clone, and memory only
while it runs. **When the base is replaced** (above, or as on 2026-11-17), the clones are made again:
remove each (`Remove-VM`, then its own folder, which `host/New-TestbedClone.ps1` made beside its
source's and which holds every file of it), run `host/New-TestbedClone.ps1 -Source OutlookAI-Build -Name
OutlookAI-Build2,OutlookAI-Build3 -Execute`, prove each with `-VMName`, and record them in `testbed.json`'s
`vmPools` - whose check in the runner's `-SelfTest` fails while a clone names a base its source no longer
has. Runbook section 4.7 is the record.

**Why every run starts from the same checkpoint.** The runner restores `CP-04-SDK11-TEST-READY-UTC`
before every run and again after it, and saves the VM, so a run starts from a machine
byte-identical to the last one's start, leaves nothing behind - not a NuGet cache, not an HKCU
value, not a test host that failed to exit - and holds no RAM between runs. Its banner gives the
alternatives and why they lost. Reverting discards the run's state the way Hyper-V's own Apply
does; it is not a restart, and there is nothing on this VM a run must keep. Restarts, which only
a rebuild needs, go through `host/Restart-Guest.ps1` like any guest's: run 2026-10-03 on this VM
with no Office on it, it skipped the Outlook quit and restarted in 26 s.

**Building it from nothing** - the commands that built it on 2026-10-03, every one a script in
this directory or a Hyper-V or Windows command, with the media `MEDIA.md` names:

| # | Step | What runs it | Where |
| --- | --- | --- | --- |
| B1 | The answer volume | `host/New-AnswerFile.ps1 -VMName OutlookAI-Build -ComputerName OAI-BUILD -RepoRoot <main checkout>` | host |
| B2 | Create it, attach both ISOs, boot | `host/New-TestbedVm.ps1 -Name OutlookAI-Build -IsoPath .work\media\Win11_25H2_EnglishInternational_x64_v2.iso -AnswerIsoPath .work\testbed-answer\OutlookAI-Build\OutlookAI-Build-unattend.iso -ProcessorCount 4 -MemoryStartupBytes 6GB -StaticMemory -Execute -Start` - no `-SwitchName`, so the adapter stays disconnected. `-StaticMemory` did not exist on 2026-10-03: the build got `New-VM`'s dynamic memory (512 MB to 1 TB) and was made static by hand - a graceful `shutdown.exe /s /t 0` inside it, `Set-VMMemory -DynamicMemoryEnabled $false -StartupBytes 6GB`, `Start-VM` - and the switch now does that at creation | host |
| B3 | Windows installs itself; then eject, `CP-01-WIN-CLEAN`, delete the answer ISO | `host/New-TestbedVm.ps1 -Name OutlookAI-Build -CompleteInstall -Execute -RepoRoot <main checkout>` - the first logon wrote `DONE` 10 minutes after the start, all 14 steps; this was the first real run of `-CompleteInstall`, and it took three attempts (§5's row for the script) | host |
| B4 | Stage the SDK, the source and the feed | `host/Publish-LiveTierPayload.ps1 -Ref <commit> -ExpectedSha512 <MEDIA.md's hash>`, then `host/Copy-ToGuest.ps1 -VMName OutlookAI-Build -RepoRoot <main checkout>` for the SDK installer (to `C:\OutlookAI-Q5\media\`), `Source.zip`, `NuGet.zip` and `guest/Install-DotnetSdk.ps1` (to `C:\OutlookAI-Q5\`) | host |
| B5 | Install the SDK | over PowerShell Direct - elevated, session 0, no COM in any of it: `Set-ExecutionPolicy -Scope Process Bypass -Force` (a fresh guest's policy is Restricted), `Expand-Archive` the two zips into `C:\OutlookAI-Q5\src` and `C:\OutlookAI-Q5\nuget-offline`, then `C:\OutlookAI-Q5\Install-DotnetSdk.ps1 -ExpectedSha512 <hash> -Execute` - `TEST-READY` | guest |
| B6 | Restart, then verify from a new session | `host/Restart-Guest.ps1 -VMName OutlookAI-Build -Execute`; `Install-DotnetSdk.ps1 -Verify` - `TEST-READY` | host, guest |
| B7 | **The base checkpoint, taken RUNNING** | let it settle - its CPU read 0 % within a minute of the verify - with no PowerShell Direct session open, then `Checkpoint-VM -Name OutlookAI-Build -SnapshotName CP-02-SDK-TEST-READY`. Taken running so that a restore resumes in seconds instead of booting; its saved memory is 1.6 GB on disk, not the 6 GB of RAM. Every run restored it until B9 | host |
| B8 | Prove it | `host/Invoke-TestsOnBuildVm.ps1 -Ref <a commit whose result is known>` - 3,005 of 3,005 at `e4b00fa` | host |
| B9 | **The zone, UTC, and the base every run restores** (Q126 (a), 2026-10-03) | under a lease (`host/Set-TestbedLease.ps1 -VMName OutlookAI-Build`, taken only when none is live and the runner's lock is free): restore `CP-02-SDK-TEST-READY` and start it; over PowerShell Direct `Set-TimeZone -Id UTC`, and from a new session `Get-TimeZone` and `tzutil /g` read `UTC`; `host/Restart-Guest.ps1 -VMName OutlookAI-Build -Execute`, so that no process keeps the old zone; `Install-DotnetSdk.ps1 -Verify` - `TEST-READY`; settle as B7, then `Checkpoint-VM -Name OutlookAI-Build -SnapshotName CP-03-SDK-TEST-READY-UTC`, restore it, save the VM and release the lease. Every run restores it | host, guest |
| B10 | Prove it in UTC | `host/Invoke-TestsOnBuildVm.ps1 -Ref <a commit whose result is known>` - 3,818 of 3,818 and 27 of 27 self-tests at `e5bbb4b`, as in W. Europe; the summary's `machine` line reads `UTC` | host |
| B11 | **The .NET 11 SDK beside .NET 10, and the base every run restores since 2026-11-18** (Q172) | on each member of the pool in turn, under its runner lock and a lease: restore `CP-03-SDK-TEST-READY-UTC`; put the two installers (`MEDIA.md`, "The .NET SDK"), and `Source.zip` and `NuGet.zip` staged from a commit (`host/Publish-LiveTierPayload.ps1 -Ref <commit>`), on a disc image and attach it - over PowerShell Direct the installers alone took 142 s; copy them in, eject it; `Install-DotnetSdk.ps1 -InstallerPath C:\OutlookAI-Q5\media\dotnet-sdk-10.0.404-win-x64.exe -ExpectedSdkVersionPrefix 10.0.404 -ExpectedSha512 <hash> -Execute`, then `Install-DotnetSdk.ps1 -ExpectedSha512 <11.0.100's hash> -Execute` - each `TEST-READY`, the second building the staged .NET 10 suite with SDK 11; `host/Restart-Guest.ps1 -Execute`; `Install-DotnetSdk.ps1 -Verify` from a new session - `TEST-READY`; settle as B7; `Checkpoint-VM -SnapshotName CP-04-SDK11-TEST-READY-UTC`, restore it, save. A clone makes its own the same way, from its copy of `CP-03` (`testbed.json`'s `vmPools`, `madeOnTheClone`). `CP-03` stays, for the branches whose runner still names it. Runbook section 4.12 is the record | host, guest |

Add `OutlookAI-Build` to nothing else: `host/Invoke-TestbedIdleSave.ps1` already lists it (§5b).

**Office, later, if a test ever needs it** (none does today - D3). An optional step on top of
`CP-04-SDK11-TEST-READY-UTC`: copy `.work\office-odt\` in, `setup.exe /configure Testbed.xml`
(`MEDIA.md`'s testbed configuration), `guest/Set-OfficeFirstRunSuppressed.ps1 -Execute`, settle,
take `CP-05-OFFICE-INSTALLED` running, and in ONE commit change the runner's `$BaseCheckpointName` and
`testbed.json`'s `buildVm.runnerBaseCheckpoint` and `checkpoints` to it - the runner's `-SelfTest`
fails while the two disagree. Not run: nothing has needed it.

**Rebuilding the base when the packages move.** A revision that needs a NuGet package the base
feed lacks still passes: since 2026-12-28 the runner has the revision's packages ready before it
takes a VM (`host/PackageFeedStore.ps1`), staged once for every run that needs the same ones, and adds
to the VM's feed what that lacks - a few seconds a run. Until then every run found it out on the VM and
held it while they were staged, 1 to 2 minutes a run on a quiet PC and 2.5 to 9 on a full one. To spare
those seconds too, restage from a newer commit
(B4, B5 with `-Execute` and `-Verify`), restart, check that `Get-TimeZone` still reads `UTC` (the zone
travels with the disk), settle and replace `CP-04-SDK11-TEST-READY-UTC` (`Remove-VMSnapshot`, then
`Checkpoint-VM` under the same name, as B7 and B9 take theirs) - on every member of the pool, or
remake the clones - and record the commit in `testbed.json`'s `buildVm.baseFeedStagedFrom`.

**The base was made again on 2026-11-17**, so that `vmadmin`'s password never expires (section 4):
the old `CP-03-SDK-TEST-READY-UTC` restored with time synchronisation off, so that its clock stood before
the expiry and PowerShell Direct still logged on, the flag set, time sync back on, and a new checkpoint
taken under the same name, so every runner uses it unchanged. The old one is kept as
`CP-03-SDK-TEST-READY-UTC-PW-EXPIRES`; `CP-01` and `CP-02` keep the old expiry. A VM installed from an
answer volume built after that day sets the flag at its first logon. Runbook section 4.5a.

---

## 1d. The fourth machine: `OutlookAI-Exchange`, where the Exchange-only tests run

**Two Microsoft 365 mailboxes and nothing else.** Built 2026-10-03 (Q108 to Q111) with one: the
Exchange VM's mailbox, production but of lower value than the maintainer's others and his test hub
on the workstation all along. On 2026-10-08 he added a second, his dedicated test account, in his
words *"the account you can use extensively for tests"*: since then the test account is the live
tier's WRITABLE hub and the real mailbox a read-only bystander (§4e). Neither address is written in
this repository (Q189): `testbed.json` names each by its role and reads the address at run time from
its gitignored credential file (runbook §4.4a). Both in Outlook's cached mode in one profile, both
indexed by Windows
Search. No PST, no mail sink, no generated population. It runs the live tests that need an Exchange
profile - `Requires=CachedExchange`, with every other test whose capabilities it has, read and write;
`Requires=DelegateStore` in a second Outlook profile, where the test account's mailbox is somebody
else's (§4e; Q109) - which until Q116 (a) ran read-only on his workstation. Its runs are §4e, its record `testbed.json`'s `exchangeVm`
block and `liveTestSettings.OutlookAI-Exchange` section, and its build-out the runbook's §4.4.
Computer name `OAI-EXCHANGE`.

**The one testbed VM with internet** - Hyper-V's Default Switch NAT - by the maintainer's exception
to the Dependencies rule (Q111, `AGENTS.md`), because its mailbox lives in his Microsoft 365 tenant.
It is connected only after `CP-01-WIN-CLEAN`, so the Windows install is the other guests' offline one.
Everything else is the other guests' media, unchanged (`MEDIA.md`).

**Built 2026-10-03** - every step a script here or a Windows or Hyper-V command:

| # | Step | What runs it | What it gave |
| --- | --- | --- | --- |
| E1 | The answer volume | `host/New-AnswerFile.ps1 -VMName OutlookAI-Exchange -ComputerName OAI-EXCHANGE -RepoRoot <main checkout>` | |
| E2 | Create it and boot | `host/New-TestbedVm.ps1 -Name OutlookAI-Exchange -IsoPath .work\media\Win11_25H2_EnglishInternational_x64_v2.iso -AnswerIsoPath <E1's ISO> -ProcessorCount 4 -MemoryStartupBytes 8GB -StaticMemory -Execute -Start` - no `-SwitchName`. Built with `-VhdPath`, a disk folder of its own; since 2026-11-30 the script puts a VM, its disks, checkpoints and spec in a folder of its own in the testbed's project folder (`-ProjectPath`, read from the testbed VMs that exist), where `Move-VMStorage` moved this one that day (runbook section 4.16) | `AutomaticStartAction Nothing`, `AutomaticStopAction Save` |
| E3 | Windows; then eject, `CP-01-WIN-CLEAN`, delete the answer ISO | `host/New-TestbedVm.ps1 -Name OutlookAI-Exchange -CompleteInstall -Execute -RepoRoot <main checkout>` | first logon `DONE` about six minutes after the start |
| E4 | Internet, and no restart under a run | `Connect-VMNetworkAdapter -VMName OutlookAI-Exchange -SwitchName 'Default Switch'`; then, over PowerShell Direct, the documented Windows Update policy under `HKLM:\SOFTWARE\Policies\Microsoft\Windows\WindowsUpdate\AU`: `NoAutoUpdate` 0, `AUOptions` 4, `NoAutoRebootWithLoggedOnUsers` 1 | updates still install - Defender's signatures stay current, which keeps Outlook's programmatic-access prompt away without Q80's policy (not applied: it is for offline guests) - and Windows never restarts under the autologon session |
| E5 | Office | `.work/office-odt/setup.exe` and `Testbed.xml`, unchanged, in with `host/Copy-ToGuest.ps1`; `setup.exe /configure Testbed.xml` over PowerShell Direct; the configuration, which holds a product key, deleted from the guest; step 4b's `guest/Set-OfficeFirstRunSuppressed.ps1 -Execute` and `-Verify` in session 1, staged in `C:\OutlookAI-Q5` as §1 step 4a stages the guest scripts - `guest/ScriptHelpers.ps1` beside them, as for E7 and E14; checkpoint `CP-02-OFFICE-INSTALLED` | 2.3 min, online: 16.0.17932.21000, `ProPlus2024Volume`, x64, updates off. Licence `VOLUME_KMSCLIENT`, out-of-box grace: no KMS host is reachable, so nothing was activated and nothing consumed |
| E6 | The account, at Outlook's FIRST start | `host/Invoke-ExchangeSignIn.ps1 -VMName OutlookAI-Exchange -Mode NewProfile -StartOutlook -RepoRoot <main checkout>`, with `guest/Connect-ExchangeAccount.ps1` staged in `C:\OutlookAI-Q5` beside `guest/OutlookMapiInterop.ps1` and `guest/Register-InteractiveTask.ps1`. Outlook starts NOT elevated, with no profile, and opens its own account setup | profile `Outlook`: one Exchange account, `ExchangeConnectionMode` 700 (cached, connected), its mailbox an `.ost`; device registration declined - `dsregcmd`: AzureAdJoined NO, WorkplaceJoined NO. Proven from `CP-02` in 2 min 51 s. No MFA code was asked for on either sign-in, so the code step has not yet met a real code page |
| E7 | The index | `guest/Set-OutlookIndexingDisabled.ps1 -Verify -SettleMinutes 1 -WaitMinutes 10 -MinimumOutlookRows 1` - nothing to set: the unelevated Outlook added `mapi16://{SID}/` to the crawl scope itself | `INDEXED`, 180 rows under `bystander@exchange-vm.invalid($65e0d53e)`, the crawl idle; checkpoint `CP-03-EXCHANGE-SIGNED-IN` |
| E8 | The suite | step 8b: `host/Publish-LiveTierPayload.ps1 -Ref <commit>`, `host/Copy-ToGuest.ps1`, then `guest/Install-DotnetSdk.ps1 -ExpectedSha512 <MEDIA.md's hash> -Execute` over PowerShell Direct | `TEST-READY` |
| E9 | The settings | `host/New-LiveTestSettings.ps1 -VMName OutlookAI-Exchange`, then the `host/Copy-ToGuest.ps1` line it prints | `machineProfile` `ExchangeGuest`: read-only |
| E10 | The read-only run | §4e; checkpoint `CP-04-SUITE-READONLY-RUN` | |
| E11 | The branch's final commit staged, the preflight passed, the read-only run again | E8 and E9 again, `host/Invoke-ExchangeSignIn.ps1 -Mode Preflight`, §4e; checkpoint `CP-05-PREFLIGHT-READONLY-RUN`, then the VM saved | |
| E12 | The test account, 2026-10-08 | From `CP-05`: `host/Invoke-ExchangeSignIn.ps1 -VMName OutlookAI-Exchange -Mode AddAccount -Account hub -RepoRoot <main checkout>` - Outlook's own Add Account command (`ExecuteMso('AddAccount')`) opens the same "Email Account Setup" dialog, then the address, the password, "No, this app only" and Done. Outlook says "You need to restart Outlook": `host/Restart-Guest.ps1 -Execute`, `guest/Start-OutlookUnelevated.ps1 -Profile Outlook`, then `-Mode Preflight`, which checks every account `exchangeVm.accounts` records | Password accepted, no second factor asked, device registration declined (a TOTP secret has been stored since, and a code page would be answered). Two Exchange accounts, both mode 700; the test account's mailbox `ExchangeStoreType` 4 (an additional account's own mailbox), indexed as `<the test account's address>($9b7b502)`; Exchange automaps it a second time as an online entry named by its display name (item 6 below). Checkpoint `CP-06-TEST-ACCOUNT-ADDED` |
| E13 | 40 days later, 2026-11-17 | The guest account's password had expired on 2026-11-14 (Windows' default 42-day maximum; `New-AnswerFile.ps1` never set "never expires"), and PowerShell Direct refused it as "The credential is invalid": on the console, `Set-LocalUser -Name vmadmin -PasswordNeverExpires $true` from an elevated prompt, the password itself unchanged. Then `host/Restart-Guest.ps1 -Execute`, `guest/Reset-OutlookOfflineStore.ps1 -Execute` (the .ost files were older than the server after the 2026-10-08 runs), `-Mode Preflight -DefenderOnly`, `guest/Start-OutlookUnelevated.ps1 -Profile Outlook`, `-Mode Preflight` | `net user vmadmin`: Password expires Never. Both accounts `SIGNED-IN`, both .ost files rebuilt from the server. Checkpoint `CP-07-TEST-ACCOUNT-READY` |
| E14 | The add-in, 2026-11-17 (Q140 (b)) | `host/Publish-AddInPayload.ps1 -VstoRuntimePath <main checkout>\Redist\vstor_redist.exe`, the payload, the VSTO runtime and the same commit's `Source.zip` copied in, then `guest/Install-OutlookAIAddIn.ps1 -Phase Install -Execute` from the elevated task and `-Phase FirstRun -Execute` at `-RunLevel Limited` (§1 steps 5b and 7c); a restart, Outlook started with the Defender preflight first and 240 s after the boot (item 7 below), `-Mode Preflight` | `ADDIN-READY`: 8 of 13 tuning values applied, the five Cached Mode policy values left to an administrator. Checkpoint `CP-08-ADDIN-READY` |
| E15 | Office re-armed, 2026-11-18 (decision 206 (a)) | With a lease, over PowerShell Direct (elevated), `& 'C:\Program Files\Microsoft Office\Office16\OSPPREARM.EXE'`; then `host/Restart-Guest.ps1 -Execute`, and the runner from there | "Microsoft Office rearm successful.": `LicenseStatus` 5 -> 2, 30 days of grace to about 2026-12-18, `RemainingAppReArmCount` 3 -> 2. Outlook started without the Activation Wizard and made a draft at once; the write run made every item it tried to (runbook §4.4a). Checkpoint `CP-09-OFFICE-REARMED` |
| E16 | The .NET 11 SDK beside .NET 10, 2026-11-18 (Q172) | under a lease, `CP-09-OFFICE-REARMED` restored (stream E2's, Office re-armed); the two installers (`MEDIA.md`, "The .NET SDK") from a disc image attached to the running VM and copied in; `guest/Install-DotnetSdk.ps1 -InstallerPath C:\OutlookAI-Q5\media\dotnet-sdk-10.0.404-win-x64.exe -ExpectedSdkVersionPrefix 10.0.404 -ExpectedSha512 <hash> -Execute -SkipVerify`, then `guest/Install-DotnetSdk.ps1 -ExpectedSha512 <11.0.100's hash> -Execute` over PowerShell Direct; no restart, Outlook untouched; the VM saved | `TEST-READY`: SDK 11 built the staged suite offline, 4,318 tests discovered, 17 of 17 run. Checkpoint `CP-10-SDK11` (runbook section 4.12) |
| E17 | Office re-armed again, 2026-12-15 (decision 220 (a)) | With a lease, over PowerShell Direct (elevated), `& 'C:\Program Files\Microsoft Office\Office16\OSPPREARM.EXE'`, 2.56 days before the grace ran out; no restart, Outlook untouched | "Microsoft Office rearm successful.": `LicenseStatus` 2 stays 2, 30 days of grace again, to about 2027-01-14, `RemainingAppReArmCount` 2 -> 1 - one re-arm left (TODO.md), and after it a volume key the maintainer supplies (decision 220 (c)). Checkpoint `CP-11-OFFICE-REARMED-2`, taken running: the newest, the one a run that names a checkpoint restores - never `CP-10-SDK11` or older, whose grace ran out on about 2026-12-18 (runbook §4.4a) |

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
   refuses a visible `NUIDialog` as well, so the next one is named instead of parking a restart.
6. **Exchange automaps the test account into the real mailbox's.** After the restart a THIRD store
   appeared, named by the test account's display name, `ExchangeStoreType` 1, online - the test
   account's mailbox once more, as a delegate store under the real mailbox's account, which therefore
   holds Full Access to it. It is the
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
   says so, and the runner's summary records the count (`Testbed/MEDIA.md`, "The Exchange VM past
   grace"). And an Outlook started 38 s and 79 s after a boot met the Object Model Guard prompt on its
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

**The guest has a .NET runtime and no SDK.** Nothing can be compiled there. Every binary the
testbed runs is published on the host and copied in - that is what `host/Publish-GuestPayload.ps1`
is for, and it is why the guest's working directory holds `McpServer.zip` and `Tools.zip`.
(Verified on the guest 2026-08-24: runtime 10.0.10, no SDK.)
**Corrected 2026-09-27: both guests have an SDK now, for one job.** `guest/Install-DotnetSdk.ps1`
installs it from staged media (`MEDIA.md`) - `OutlookAI-Indexed` first, 2026-09-17,
`OutlookAI-Unindexed` on 2026-09-24, both again on their rebuilt lines on 2026-09-27
(`Docs/live-tier-on-the-vm.md` §4.1 step 7, §4.1c, §4.2 step 6, §4.2b step 4.6) - and the live
suite is BUILT there, offline, from what `host/Publish-LiveTierPayload.ps1` stages. The server and
tools the other scripts drive are still published on the host and copied in, as above.

**PowerShell Direct lands in session 0, and Outlook can never finish starting there.** Anything
that touches COM - every corpus verb, the MCP server, the live suite - has to run in the
interactive console session. The route is a scheduled task registered with
`LogonType=Interactive`, which lands in session 1; `guest/Register-InteractiveTask.ps1` is that
recipe, and it is the single piece of knowledge that was hardest to reconstruct. Autologon is
enabled on the guest (`AutoAdminLogon=1`, user `vmadmin`), which is what keeps a console session
alive for the task to land in - and on a guest built from `guest/autounattend.template.xml` that
comes out of the answer file rather than from someone remembering to switch it on.

A corollary worth stating because it costs an afternoon otherwise: **an elevated or
scheduled-task process's stdout cannot reach the caller.** Output goes to a file, and the caller
polls the file. Every script here does that.

---

## 3. The corpus parameters, and why they are committed

`testbed.json` carries four values that matter more than anything else in this directory:

```
corpusId  vm2      seed  7777      anchor  2026-08-19      itemCount  20000
```

Those four, plus the generator's default shape, deterministically reproduce the corpus that
**every published sweep and frame measurement in this repository is a statement about** - the
~12 s-per-store sweep behind `SweepBudgetMs`, the 10,734,599-byte frame high-water behind
`SweepBodyBytesBudget`, and the seven-day window those numbers were taken over - which this
corpus fills with 1,612 items across four folders, enough that the 200-per-folder cap engages
and the sweep actually reads 758 of them.

They were not written down anywhere until 2026-08-24. `Docs/live-tier-on-the-vm.md` and
`Docs/corpus-measurement-plan.md` both used `vm1 / 4242 / 2026-08-01 / 40000` as a worked
example, and a reader had no way to know the real corpus differed in all four.

**How they were established, so the claim can be checked rather than believed.** The header line
of the recovered manifest carries them, and `corpus-plan` re-run on the host with exactly these
four arguments reproduced the per-folder counts the docs quote (Inbox 10,912 / Sent Items 4,964 /
Deleted Items 2,461 / Junk Email 1,663) and the seven-day window count (1,612). Those numbers
appear in `Docs/magic-numbers.md` and `Docs/autonomous-session-log.md` as measured facts, so the
match is between two independently recorded things rather than a tautology.

`testbed.json` also carries the whole expected plan output, so a rebuilder can tell a correct
rebuild from a subtly different one without needing the old store to compare against.

**Its `vmName` says `OutlookAI-TestVM`, and it stays that way.** That field is *provenance* - the
guest these numbers were taken on - not a build target, and the two are now labelled apart in the
file itself. Repointing it at `OutlookAI-Indexed` would assert that measurements were taken on a
machine they were not taken on, which is worse than a name that looks stale; emptying it would
throw away the one record of where the numbers came from. It changes when the measurements
themselves are retaken, and the whole record changes with it. The machines in use are named in
§4a, and nothing defaults to any of them.

**That machine no longer exists: `OutlookAI-TestVM` was retired and deleted on 2026-10-03**
(Q105 (a), `Docs/overnight-review-2026-10-03.md`), unused since the two guests and the build VM
took over - and the store holding this corpus went with it. `testbed.json` marks its record
retired (`vmRetired`, and `retired` on the `vm2` row of `corpusIdConvention`) rather than dropping
it: the four parameters still reproduce the corpus, and the published measurements are still
statements about that machine. Do not build a new VM under its name.

**The manifest itself is deliberately NOT committed.** It is 2.9 MB of EntryIDs describing one
machine's mailbox state, a build regenerates it, and it belongs in the gitignored
`McpServer/OutlookAI.McpServer.Tests/live-fixtures/` directory - which is where the recovered
copy now lives, as `live-fixtures/vm-corpus/corpus-vm2.jsonl`. Since 2026-10-03 the store it
describes is gone with its guest, so there is nothing left for it to tear down; it stays as the
record of what the corpus was.

### Every guest gets its OWN corpus id, and the manifest is named after it

**Two guests, one manifest file, and the file is the only thing that can remove a corpus.** A
manifest is named `corpus-<corpusId>.jsonl` - after the **corpus**, not after the guest - and
`host/Copy-FromGuest.ps1` lands every guest's manifest in the same shared directory. With one
guest that is harmless. With two it is not: the second pull replaces the first's manifest, and a
manifest is the EntryID allowlist `corpus-teardown` requires (EntryID **and** ordinal tag, both,
always) as well as the file `corpus-verify` reads for freshness. Lose one and that corpus becomes
items in a real store that nothing is entitled to delete.

**The fix is different ids, not different directories.** A per-guest subdirectory would let the
two corpora keep one name and hide the collision behind a path. They are not one corpus: different
machines, different index state, genuinely different populations - and they already have to be
told apart in each machine's settings file and in every measurement that quotes one. The id is
what names the population, so the id is what has to differ.

**"Measurements and logs get a directory per guest" below gives those files exactly the directory
this paragraph refuses the manifest, and that is not a contradiction** - the two halves of the
pull are wrong in different ways. Read them together before changing either.

| Corpus id | Guest | Indexed | State |
| --- | --- | --- | --- |
| `vm2` | `OutlookAI-TestVM` - **retired and deleted 2026-10-03** | **unrecorded** | **built and measured, and gone with its guest** - section 3 above is its record, and the id stays reserved |
| `vm-indexed` | `OutlookAI-Indexed` | yes | **built, 20,000 items** - below the 160,000 decided for this guest, so not yet the corpus its settings need. `Corpus A` in the store layout. Seed and anchor not recorded (corrected 2026-09-27 from `Docs/live-tier-on-the-vm.md` sections 2.4, 4.2b and 8 item 22; it said "not built") |
| `vm-unindexed` | `OutlookAI-Unindexed` | no | **built, 20,000 items, census clean**. `Corpus B` in the store layout, in the corpus profile only. Seed and anchor not recorded (corrected 2026-09-27 from `Docs/live-tier-on-the-vm.md` sections 2.9 and 4.1a; it said "not built") |

**Why those two names.** They name **the property that actually differs** - the index state - which
is the only reason the two guests exist; a rebuilder reading `corpus-vm-indexed.jsonl` in a shared
directory knows what it is without opening it, which is exactly what failed here. They map
one-to-one onto the guest names, so there is no second mapping to remember or get wrong. They are
hyphenated rather than underscored on purpose: `_` is DASL's single-character wildcard, and an id
containing one turns `CorpusPlan.DaslSubjectFragment` from an exact match into a superset -
harmless, because every caller re-checks the EntryID, but there is no reason to spend it. And
**neither id contains the other**, the same discipline `T1/CorpusTagSeparationTests` enforces on
the two subject tags, so a substring search for one corpus can never select the other. `vm3` and
`vm4` would have satisfied "distinct" and told a reader nothing, which is the modelling error this
decision exists to avoid.

`vm2` keeps its name. It is provenance - the corpus every published measurement is a statement
about - and renaming it to fit a convention invented afterwards would break the pin
`Tools/Checks/check-testbed-references.ps1` holds across `testbed.json`,
`guest/Build-Corpus.ps1` and `Docs/corpus-measurement-plan.md`, for no gain.

`testbed.json` carries this as **`corpusIdConvention`, a separate top-level key** rather than
extra fields on `corpus`. That separation is the point: `corpus` is a record of one corpus that
exists and was measured, and everything in it was read off a machine. The convention block is a
naming rule plus reserved ids, each with a status citing where its state is recorded, and its seed,
anchor and count stay explicitly `null` until someone reads them off that corpus's manifest header -
`null` there means **not recorded**, which since 2026-09-27 is no longer the same as "not built":
both guests' corpora exist, and neither's parameters have been read. Folding the two together
would put unmeasured placeholders in the one place this repository treats as measured fact.

**Whether the two new corpora share a seed and anchor is still open** (`Docs/live-tier-on-the-vm.md`
section 8, item 16). Nothing here settles it, and nothing here needs to: two corpora may share
every generator parameter and still must not share an id, because the id names the population and
those are two different stores either way.

**The backstop, for the day somebody reuses an id anyway.** `host/Copy-FromGuest.ps1` refuses to
replace a file that is already in the destination and holds different content, unless `-Force` is
passed. It hashes the guest's copy before it copies anything, so the refusal happens instead of
the overwrite rather than after it, and the message says what the file is for. **The guard now
covers every file it pulls**, not only manifests - but the manifest is the reason the guard has to
be able to fire at all, and that is what keeps manifests in the shared root (next section).

### Measurements and logs get a directory per guest, and that is a different fix

`measure.jsonl` and the `*.log` files had fixed names in a shared directory, so with two guests
**every second pull silently overwrote the first**. That is not a tidiness problem: comparing the
indexed and the unindexed guest is the entire reason there are two of them, and replacing guest
one's transcript with guest two's destroys exactly the comparison the two-VM design exists to
produce. The loss looks like nothing at all.

**Decided 2026-09-15: the pull lands per guest.**

| What | Where it lands | Named after |
| --- | --- | --- |
| `corpus-<corpusId>.jsonl` | `<Destination>\` - the shared root | the **corpus** |
| `measure.jsonl`, `*.log` | `<Destination>\<VMName>\` | the **machine** |

**Why a directory here when the section above refused one for manifests.** Because the two files
are wrong in different ways, and the fix has to match the fault:

- For the **corpora** the **identity** was wrong. Two genuinely different populations shared one
  id, and the id is what appears in every subject, in the teardown match and in every measurement
  that quotes one. A directory would have let them keep that one name and hidden a modelling error
  behind a path. So the *names* had to change.
- For **measurements and logs** the identity is correct. There is one thing called "the
  measurement transcript" and this really is it; what differs between two copies is **which
  machine produced them**, which is precisely what a directory expresses. Stamping the machine
  into the file name would invent an identity these files do not have.

Rename what is genuinely two different things; separate by directory what is one kind of thing
arriving from two different places.

**The manifest deliberately stays in the shared root.** Moving it down with the rest would disarm
the backstop above: that refusal can only fire when two different contents arrive at **one path**,
and a per-guest directory guarantees they never do. Two guests mistakenly given the same corpus id
would quietly stop colliding and the modelling error would go back to being silent - the state the
id decision was made to end. The cost is that one pull lands in two places; that is the price of a
guard that can still fire.

**An existing flat destination from an earlier pull is left exactly where it is.** A destination
used before this change may hold a `measure.jsonl` or a `.log` at the root. The script does not
move them and does not delete them, because **which guest wrote them is recorded nowhere** - that
is the defect being fixed, and filing them under a guess would turn a stale file into a false
attribution in the very comparison this exists to protect. It names them on every pull until they
are gone. Move them into the right guest's directory if you know which one it was; delete them if
you do not.

### What is actually in the store on the VM

Reconciling the plan against the census taken straight after the build. **Both differences this
section used to describe are now fixed, so the expectation is that plan and store MATCH EXACTLY** -
the middle column is history, kept because each number is what makes the fix checkable:

| Folder | Plan | Store, 2026-08-19 | Expect today |
| --- | --- | --- | --- |
| Inbox | 10,912 | 10,912 | 10,912 |
| Sent Items | 4,964 | 4,964 | 4,964 |
| Junk Email | 1,663 | 1,663 | 1,663 |
| Deleted Items | 2,461 | 2,467 (+6 probe items) | **2,461** |
| Outbox | 0 | 2,761 (+2,761, all unread) | **0** |

**The Outbox residue** is the known `MSGFLAG_SUBMIT` defect, and 2,761 is the second independent
confirmation of its identity: it is *exactly* the plan's unread count, not approximately. The
first confirmation was the 40,000-item build's 5,532. The build now clears `MSGFLAG_SUBMIT` on
every item, so a rebuild today should leave the Outbox empty - **and if it does not, that is the
signal that the fix did not take**, because the count is predictable in advance.

**The Deleted Items residue was the probes' own litter, and the figure this table used to print
was too low.** Each rung of the placement ladder (4 rungs) and the date ladder (2 rungs, plus up
to 2 compensated re-tries) creates one throwaway item and deletes it in a `finally` - and
`MailItem.Delete()` is a SOFT delete, so every "deleted" probe item became a permanent resident of
Deleted Items under an EntryID no manifest records. **One `corpus-build --execute` therefore left 6
to 8 of them, and following the committed `Testbed/guest/Build-Corpus.ps1 -Execute` left 12 to
16** - that script runs a standalone `corpus-probe --execute` of its own and the build then probes
again. The +6 in the table is from the 2026-08-19 hand-run, which did not run the standalone probe.
A probe interrupted between the item's save and the capture of its EntryID additionally stranded
one item in **Drafts** permanently, because the delete was gated on having an id.

**Since 2026-09-16 the expected figure is 0.** Both probes purge their own residue - once at the
start of each pass, which is what heals a store built before this change, and again after each
item's soft delete - selecting by the reserved probe ordinal and deleting under the same two-key
rule as a teardown. The census counts probe items in their own number, excludes them from every
corpus statistic, and gives them their own sentence, so a non-zero count is reported as
`N throwaway probe item(s) were left behind` rather than as a duplicated ordinal. **A non-zero
count today means a store built before 2026-09-16, or a probe killed mid-run; re-running
`corpus-probe --execute` clears it.**

**"All unread" was a property of the tooling of the day, and is no longer one.** On 2026-08-19 the
probes wrote a read state only on the two rungs that clear `MSGFLAG_UNSENT`, so four of the six
items should have been READ and two UNREAD - which already does not match "all unread". Since
2026-08-24 both probes write `MSGFLAG_READ` on **every** probe item and save it, so a probe item is
created read. **What is NOT established** is whether that bit survives the soft delete into Deleted
Items: nothing on the host can settle it, no run since has recorded it, and a mis-recorded
observation fits the evidence just as well. It is moot while the expected count is 0.

### A stale corpus is REBUILT, not re-anchored

A corpus is anchored on a fixed date and every test asks its question against the clock, so
roughly six weeks after a build the narrow measurement windows select nothing - while every test
asking about them still passes, because selecting nothing is a valid answer about an empty
window. `corpus-verify` is pure, runs on the host, and refuses when that has happened.

**The repair is a rebuild: `corpus-teardown --execute` (or delete the `.pst`), then
`corpus-build`.** It is deterministic, and the recorded build was 20,000 items in 13m25s.

**`corpus-reanchor` is retired as of 2026-08-25 and refuses when invoked.** Its date writes do
not land on already-delivered items: the write method is chosen by a probe that creates
*throwaway* items - the dry run says so outright - and is then reused, unverified, on existing
ones. A run over 20,000 items reported `rewritten 20,000, refused 0, failed 0` while dating every
item inside the six minutes the tool had been running, destroying the age-band structure the
corpus exists for and overwriting the manifest with the read-back values. The command is kept
rather than deleted because the per-item write-landed guard added afterwards is what now stops it
on the first item, and that evidence is worth keeping. Run it and it tells you all of this.

---

## 3b. The settings file must declare a BYSTANDER, and the corpus store is one

**The live tier refuses to start without one.** `bystanderStoreDisplayNames` in
`live-test-settings.json` names the stores the count tripwire watches and **nothing** writes to.
If that leaves no watched store which is both non-hub and denied every write, the tier refuses at
the top of the run and names the two keys to edit. There is no flag that turns the refusal off.

That is not bureaucracy. The tripwire exempts the hub, because the hub is where the suite writes.
A configuration with nothing else to look at still censuses every folder, still identifies
nothing, and still prints `0 failure(s)` - a line produced by arithmetic that could not have
reached any other answer, and which then sits in a run report looking exactly like an earned one.

**The corpus store is declared a bystander too, and this one is load-bearing.** No live test
writes to a corpus: the freshness check reads the manifest and never the store, and re-anchoring
is an operator action run from the accountless profile. But a guest names its corpus store in
`expectedStoreDisplayNames` - that is the list `outlook_health` and `list_accounts` read - and every
non-hub entry of that list is inside the identity-draft grant unless something says otherwise. Left
undeclared, two different code paths write into the measurement corpus:

* **the identity tests** create one draft per granted store - so they would draft into the corpus
  the moment this machine gains the dummy mail account it is getting;
* **the post-run artifact sweep** counts subjects carrying `[OutlookAI-McpTest]` and deletes what
  it finds - and the corpus generator *used to* put that exact tag at the front of every corpus
  subject, so the sweep would have found the whole corpus and tried to remove it.

Declaring the store turns both into a refusal at the write guard instead.

**Since 2026-08-25 the sweep half is closed at source as well: corpus items carry their own tag,
`[OutlookAI-Corpus]`.** The bystander declaration was a configuration fix for something that
should never have been possible by construction, and it left the sweep *failing* on the corpus
store rather than skipping it - a store deliberately full of tagged items can never satisfy "zero
tagged artifacts", and a run whose normal outcome is a refusal gets muted. A corpus subject now
contains the text `OutlookAI-McpTest` nowhere at all, so it cannot match the sweep's DASL
prefilter or its `Contains`, whatever any settings file says. `T1/CorpusTagSeparationTests` fails
the build if the two tags are ever made equal again, or if either starts containing the other's
bracket-free fragment.

**Keep declaring the corpus store a bystander anyway.** It is what stops the identity tests
drafting into the corpus, which is a separate path and still open.

**Declare only corpus stores this Outlook profile actually mounts.** A declared bystander is
watched whether or not any other list names it, so a name the profile does not have gets
censused, is not found, and refuses the tier. `Corpus B` lives in the *other* Windows account's
profile (`Docs/live-tier-on-the-vm.md` §1.1), so it belongs in that machine's settings file,
declared the same way - not in the indexed account's.

**One consequence to know about before the first run.** With the hub, the corpus store and the
plain bystander all accounted for, the **three-store floor** leaves the identity tests no store
they may draft in, so they iterate an empty list. **They no longer pass silently when that
happens** - as of 2026-09-15 they announce `PROVED NOTHING:` with the reason and refuse outright
on a `Production` profile, and they carry `Requires=IdentityAccount` as well as
`Requires=MailAccount`.

**The fix is a build step, not a caveat to live with:** `Docs/live-tier-on-the-vm.md` §2.8b adds
a second mail account, declared in `expectedStoreDisplayNames` and named nowhere in
`bystanderStoreDisplayNames`. Build it and the tests prove something instead of announcing that
they cannot. **Do not "fix" an announcing machine by adding `&Requires!=IdentityAccount` to the
filter** - that deselects the tests and deletes the only record that the identity path is
unverified, which is the vacuous green both mechanisms exist to prevent.

**What the tier refuses, and what it does not - corrected 2026-09-24 (Q77).** An earlier version of
this section and of the runbook said a store named in only one of `expectedStoreDisplayNames` and
`bystanderStoreDisplayNames` refuses the tier. The code does not do that, and the maintainer chose to
correct the documents rather than the loader. A store declared in `bystanderStoreDisplayNames` alone
is still censused - the census adds every declared bystander back in, on purpose
(`T1/TripwireBystanderStoreTests.TheCensusWatchesEveryDeclaredBystanderEvenOneNoOtherListNames`) - and
a store named in `expectedStoreDisplayNames` alone is inside the identity-draft grant, which is
exactly the identity account's shape. The tier refuses only when no watched store is left that is
both non-hub and denied every write. `host/New-LiveTestSettings.ps1` still holds a guest to naming
every declared bystander in `expectedStoreDisplayNames` as well, because that list is what
`outlook_health`'s reachability check and `list_accounts` read.

**Two lists since 2026-09-24 (Q70): WATCHED and INDEXED.** `expectedStoreDisplayNames` used to be
both the stores the census watches and the stores every index test demands an index scope of, and
the identity store - watched, written to, holding almost nothing - could not be described
truthfully by one list. So `indexedStoreDisplayNames` now says which stores the index tier
measures, in order: **the hub first, the bystander second, the corpus last**, because several index
tests read entry 0 and the exclude-subfolders measurement reads the first non-hub entry. Absent, it
means the watched list, which is what every older settings file meant. On the unindexed guest it is
empty, and every index test there refuses rather than iterate nothing. The renderer holds the order,
and requires every indexed store except the corpus to be named as an `.invalid` address: the product
finds a small store in the index only through mail addressed to it, and only for a name shaped like
an address. `Docs/live-tier-on-the-vm.md` §1.3 and §2.10 have the whole of it.

**The bystander, the hub and the identity store are POPULATED BY THE GENERATOR** -
`corpus-build --population bystander|hub|identity`, 300, 56 and 8 tagged items, deterministic from a
seed recorded in `testbed.json` under `corpusIdConvention.populations`. The bystander is named as an
address too (`bystander@vm.invalid` in the example). The old objection - that the generator tags
everything and a bystander must be untouched - does not hold: the tag is `[OutlookAI-Corpus]`, which
no artifact sweep can select, and no test writes to the store either way. `Docs/live-tier-on-the-vm.md`
§3b is the procedure, and says what only a guest can answer.

---

## 4. Credentials

**Never in this repository. It is public, and a guest password has already been published from
it once** - it survives in git history and had to be rotated.

| What | Where it lives | How to create it |
| --- | --- | --- |
| Guest account password (PowerShell Direct, autologon) | `McpServer/OutlookAI.McpServer.Tests/live-fixtures/vm-credentials.json`, gitignored | Set it when you create the account. It must **never expire**: Windows' default maximum age is 42 days, and an expired password ends PowerShell Direct ("The credential is invalid") and the autologon. `guest/Complete-FirstLogon.ps1` sets it at a new guest's first logon (`Set-LocalUser -PasswordNeverExpires`), and `host/New-AnswerFile.ps1` refuses a volume whose first-logon script does not. Until 2026-11-17 nothing did: `OutlookAI-Exchange`'s expired on 2026-11-14, `OutlookAI-Build`'s base checkpoint would have refused every run from the same day, and the Outlook guests' would have expired on 2026-10-27 - after their frozen instants, so only an unfrozen checkpoint met it. The flag is set in every checkpoint a runner restores: the build VM's `CP-03-SDK-TEST-READY-UTC`, replaced under its own name, and the guests' new frozen checkpoints (`Docs/live-tier-on-the-vm.md` section 4.5a). Older checkpoints keep the old expiry. |
| Live-test machine coordinates (store names, manifest path, sink ports) | `McpServer/OutlookAI.McpServer.Tests/live-fixtures/live-test-settings.json`, gitignored | **On a test guest:** rendered by `host/New-LiveTestSettings.ps1` from `Testbed/live-test-settings.template.json` and the guest's `liveTestSettings` section of `testbed.json` - committable only because a guest's stores are synthetic. **Anywhere else, the maintainer's machine above all:** copy `Testbed/live-test-settings.example.json` and fill it in by hand. The renderer never writes into any `live-fixtures` directory on the host. |
| Dummy mail account password | wherever the sink is configured; the sink accepts anything | Anything. It is a loopback sink with no authentication. |
| The Exchange VM's Microsoft 365 sign-in (Q108): the account, its password and its TOTP secret | `McpServer/OutlookAI.McpServer.Tests/live-fixtures/exchange-credentials.json`, gitignored: `account`, `passwordDpapi` and `totpUriDpapi` (an `otpauth://totp/...` URI), the two secrets DPAPI-encrypted for the maintainer's Windows user on his workstation | By the maintainer. Read only by `host/Get-ExchangeCredential.ps1`, in memory, at the moment of a sign-in; never printed, logged or written anywhere else (§1d) |

`McpServer/**/live-fixtures/` is gitignored, and
`Tools/Checks/check-testbed-references.ps1` asserts that the rule still covers every path
declared absent because it is machine-local - the credential file, the settings file and the
corpus manifest among them. An ignore rule that is deleted is silent until the day something
lands.

**If you rotate the guest password after the dummy mail account exists, do not use an admin
reset.** An admin reset destroys that account's DPAPI master key, which takes Outlook's saved
account password with it. That was free in August 2026 only because the profile had no mail
accounts yet.

---

## 4a. Nothing guesses which guest you mean

**FOUR MACHINES COEXIST**: the two Outlook guests, `OutlookAI-Indexed` and `OutlookAI-Unindexed`,
the build VM, `OutlookAI-Build` (§1c), and the Exchange VM, `OutlookAI-Exchange` (§1d, 2026-10-03).
**A default that silently picks one of four is the
exact shape of mistake this testbed keeps making**, so as of 2026-09-15 there are no VM-name
defaults left in `host/`. The rule dates from the changeover, when the third machine was
`OutlookAI-TestVM` - the original guest, the one every published measurement was taken on - kept
until its replacements were proved (`MEDIA.md`, "never destroy a working testbed before its
replacement runs"). They were, and it was **retired and deleted on 2026-10-03** (Q105 (a)); the
build VM had joined the set earlier the same day.

**Two changes, decided together.**

1. **The credential's `vmName` is empty.** `host/Get-GuestCredential.ps1` refuses a credential
   pinned to a different VM, and that refusal fires *before anything else runs* - it stopped
   `New-AnswerFile.ps1 -VMName OutlookAI-Indexed` at step one while the file still said
   `OutlookAI-TestVM`. The loader only enforces the match when the field has a value, so an
   empty string means "usable for any guest", which is what one shared account across three
   machines actually needs. Pinning stays available for anyone who genuinely has one credential
   per machine.
2. **`-VMName` / `-Name` is `[Parameter(Mandatory)]`** in `Copy-FromGuest.ps1`,
   `Copy-ToGuest.ps1`, `Get-GuestCredential.ps1`, `New-AnswerFile.ps1`, `New-TestbedVm.ps1` and
   `Set-TestbedLease.ps1`. Omit it and the script asks, or fails; it never assumes.
   `Publish-GuestPayload.ps1` takes no VM name at all and correctly does not need one - it only
   builds on the host, and one payload serves both Outlook guests. The naming happens at the
   copy-in.

**One deliberate exception: `host/Invoke-TestbedIdleSave.ps1` keeps its default of all the
testbed's names** - both Outlook guests' and, since 2026-10-03, `OutlookAI-Build`'s (§1c). Its
`-VMName` is an **allowlist, not a target** - it bounds the set the saver may touch
at all rather than picking one to act on, and naming every known guest *is* the intent. Its
failure direction is the safe one too: a wrong or stale entry makes it do less (a VM is not
saved, the host keeps its RAM, and `Get-VM` shows it), where a wrong default elsewhere acts on a
machine nobody was looking at. Making it mandatory would also break the scheduled task outright -
`host/Register-IdleSaveTask.ps1` invokes it with `-NonInteractive` and no arguments, so a
mandatory parameter cannot prompt; it would throw every fifteen minutes for ever and the only
symptom would be a host that never reclaims its RAM. **Keep that list in step with the VMs that
exist:** add a new one the day it is built, because a testbed VM missing from the list is simply
never saved, and drop one the day it is deleted - `OutlookAI-TestVM` left it on 2026-10-03, the
day it was deleted.

**A POOL IS ONE MACHINE, COPIED (2026-11-17).** `host/TestbedPool.ps1` lists each source VM with its
clones - `OutlookAI-Build` with `OutlookAI-Build2` and `OutlookAI-Build3`, `OutlookAI-Indexed` with
`OutlookAI-Indexed3`, `OutlookAI-Unindexed` with `OutlookAI-Unindexed3` (since the move to .NET 11, Q172;
`OutlookAI-Indexed2` and `OutlookAI-Unindexed2` before, kept for the branches not yet moved) - each clone a
copy of its source at the checkpoint its runner restores (`host/New-TestbedClone.ps1`). Taking whichever member of a pool is
free is therefore no guess between machines: they are the same machine. What stays forbidden is a
default that picks between KINDS - a build VM, an indexed guest, an unindexed guest, the Exchange VM -
and so `host/Invoke-LiveTierOnGuest.ps1` takes `-VMName` or `-Kind`, never neither, and the build runner
takes only its own pool. `OutlookAI-Exchange` is in no pool and is never cloned.

**And one VM name is a constant, not a default: `host/Invoke-TestsOnBuildVm.ps1`'s
`OutlookAI-Build`** (2026-10-03, §1c). The rule above forbids a default that silently picks ONE OF
SEVERAL machines; the runner picks nothing - it exists to restore one VM's checkpoints, and on any
other VM that would destroy the state the live tier is built on. So it takes no `-VMName` at all,
looks the VM up in one function that refuses any other name, hands every Hyper-V call that VM
object, and proves the computer name inside reads `OAI-BUILD` before it copies anything in. Its
`-SelfTest` fails if a Hyper-V call in the file names anything else, or if a command that stops,
removes or checkpoints a VM appears in it at all.

---

## 4b. Profiles, PSTs and accounts WITHOUT the GUI - and the one part that cannot be

**Where this came from.** Everything after the Windows install was "by hand", and §2.5 of
`Docs/live-tier-on-the-vm.md` said outright that profile creation is "not recorded" with the Mail
control panel as the assumed route. That route had been driven once, through a vision model, and
it was slow and expensive enough to be worth not repeating.

**THE FIRST VERSION OF THESE SCRIPTS WAS BUILT ON A CALL THAT DOES NOT WORK HERE, and finding
that out cost one guest run.** All three profile scripts went through Extended MAPI's
`IProfAdmin`. The first time any of that code executed anywhere - 2026-09-16, on `OAI-UNINDEXED`,
Office LTSC 2024 16.0.17932.20884 - it threw `E_NOINTERFACE` on `IID_IProfAdmin`, with
`MAPIInitialize` and `MAPIAdminProfiles` both succeeding and only the QueryInterface failing. The
cause has **not** been established. All three have since been moved onto routes that do work; the
shared MAPI interop they stood on is deleted, and there is **no MAPI call left anywhere in this
repository**.
**Corrected 2026-09-27: the cause was established on 2026-09-24, and it was ours, not Office's.** The interop
declared `IID_IProfAdmin` as `{00020379-...}`; Microsoft's `MAPIGuid.h` has `{0002031C-...}`, and a
`QueryInterface` for that returns `S_OK` on the very pointer that failed, on this build
(`guest/OutlookMapiInterop.ps1`, REOPEN section; `IMsgServiceAdmin`'s IIDs were wrong too). So the
call does work here. Nothing was rebuilt on it, by decision: the replacement routes are measured and
simpler, and they stay. Every "measured broken" below means the declaration, not Office.

**The lesson, because it is the expensive half:** those scripts carried "verified by PARSING"
banners and they parsed perfectly. A script verified by parsing is a script whose syntax is
verified. What replaced that is a `-SelfTest` switch on each one - pure decision functions driven
against synthetic inputs, reading no registry and making no COM call, so they run on any machine.
Since 2026-10-03 they run on one: the build VM, through `host/Invoke-TestsOnBuildVm.ps1`, which
finds and runs every one of them (§1c) - not on the maintainer's workstation (`AGENTS.md`, Q94),
where they used to be run by hand. That still does not prove a guest run: each self-test ends
by printing the list of things only a guest can settle, and those lists are the honest statement
of what is unproven.

> **IF YOU EXTEND THOSE SELF-TESTS, DO NOT ASSERT WITH `-like`. USE `String.Contains`.**
> PowerShell's `-like` treats `[...]` as a **character class**, not as literal brackets - so
> `$prf -like '*[Account1]*'` asks "does this text contain any one of `A c o u n t 1`", which is
> true of very nearly any text. **Every section header in a `.prf` is bracketed**, so this hits the
> most interesting assertions and hits them silently: the test passes, and it passes for the wrong
> reason. Four assertions in `New-OutlookProfile.ps1` were written with `-like` and did exactly
> that before they were caught.
>
> It is the same wildcard trap as `AGENTS.md` mailbox-safety rule 2, which exists because
> `-like "*[tag]*"` once matched nearly every subject in a real mailbox and destroyed real mail.
> Here it costs a false green rather than data - but it is the same operator, the same
> misunderstanding, and worth recognising on sight. `Contains` is ordinal and case-sensitive, which
> is what an exact-name assertion wants anyway.

**Five things. Four are automatable, one is not, and two of the four now rest partly on inference
rather than on measurement** - marked below, because a reader must be able to tell which claims
have been run and which have been reasoned.

| What | How | Where |
| --- | --- | --- |
| Profile with **no mail accounts** - the corpus profile, which `corpus-build` requires | **`outlook.exe /PIM <name>`, then `guest/Add-OutlookPstStore.ps1` per named store** - the unattended route, [MEASURED] end to end on 2026-09-24 from `CP-02` (`accounts=0`, no dialog, every store under its exact name) and how both guests' corpus profiles were made. `/PIM` names its own store `Outlook Data File` and does **not** change the default profile; run it after the tier profile exists, or on a machine with no profile it also makes - and defaults to - an empty profile called `Outlook` (§1). The **`.prf` import** (`guest/New-OutlookProfile.ps1 -Execute`) is NOT the unattended route: [MEASURED] 2026-09-24 it imports within 5 s and makes the profile and its PSTs, and the account-less profile it makes then stops on "Email Account Setup" at every start, so `-Execute` refuses without `-AcceptAccountWizard`. ~~`IProfAdmin::CreateProfile`~~ failed here - on the interop's wrong IID, not on Office (corrected 2026-09-27, above) | `guest/Add-OutlookPstStore.ps1` |
| **PST with an exact display name**, `@` included | Two routes, both off MAPI. **At profile creation:** the same `.prf`'s `[ServiceN] Name=`, which maps to `PT_UNICODE,0x3001` - `PR_DISPLAY_NAME_W`. [MEASURED]: `Store.DisplayName` read back over COM as exactly `tier@vm.invalid`. **Into a profile that already exists:** `NameSpace.AddStoreEx` [MS-DOC] then a **root-folder rename** [MEASURED, `guest/Rename-OutlookStore.ps1`]. [INFERRED] only for more than one PST in one `.prf` - `UniqueService=No` is the documented key that permits it, and it has not been run with two. ~~`IMsgServiceAdmin::ConfigureMsgService`~~ is behind the broken gateway | `guest/Add-OutlookPstStore.ps1` |
| **Default-profile switch**, no prompt | **`HKCU\...\Outlook\DefaultProfile` (REG_SZ) + `PickLogonProfile`** - NOT `IProfAdmin::SetDefaultProfile`, which failed here (2026-09-16: `E_NOINTERFACE` on `IID_IProfAdmin`, Office LTSC 2024 16.0.17932.20884) - on the interop's wrong IID, not on Office (corrected 2026-09-27, above). The registry value is measured WORKING on the same guest the same day | `guest/Set-DefaultOutlookProfile.ps1` |
| The identity account's **signature** | the shipped `manage_signature` tool | `guest/Set-AccountSignature.ps1` |
| **A POP3 mail account, and its delivery store** | **nothing free can.** GUI, once per guest | `guest/New-PopAccountPrf.ps1` is the spike that proves it |

**Why the mail account is closed rather than merely hard**, because somebody will want to try
again: the object model has no `Accounts.Add` and `Account.DeliveryStore` is read-only; MAPI has
no POP3 message service to create, because account administration moved behind the undocumented
`IOlkAccountManager`; the registry has no published working recipe on 16.x and its stored
passwords are DPAPI-sealed per user per machine; and the one documented text format, a `.prf`,
cannot carry `PROP_ACCT_DELIVERY_STORE` because that is a binary EntryID and an INI file is text.
Three routes, three unrelated reasons, same answer. A paid component (Redemption) is the only
thing that plausibly closes it, this project has no third-party dependency today, and adding one
is the maintainer's call rather than a script's.

**So take a checkpoint straight after the GUI pass.** That is the whole consolation prize, and it
is a real one: everything before it is scripted and reproducible, so a checkpoint there turns the
only unscripted step from a per-rebuild cost into a **per-guest-lifetime** one.

**Why Extended MAPI WAS chosen, and why the argument collapsed.** `IProfAdmin` and
`IMsgServiceAdmin` are documented and supported, and the registry layout underneath them is
reverse engineering with no published end-to-end recipe on 16.x - so the API was the contract and
the registry was only the storage. The stronger reason was specific to this testbed: the PST
provider's configure call applies `PR_DISPLAY_NAME` **when the store is created**, and that was
believed to be the only route to a store named exactly what we asked for, because
`Store.DisplayName` is read-only in the object model and **`Namespace.AddStoreEx` adds a PST
perfectly well but cannot name it**.

That last sentence is still true and **no longer matters**, which is what unblocked all of this.
`guest/Rename-OutlookStore.ps1` measured, on this build, that `Store.DisplayName` FOLLOWS a rename
of the store's root folder - `@` included, and without breaking an account's delivery-store
binding. Four research passes had failed to settle that either way in any source, Microsoft's or
the community's. So the store can be added unnamed and named afterwards, and the one capability
that justified reaching for MAPI is reachable without it.

**A preflight that passed, and proved less than it looked.** Measured on a guest running
16.0.17932.20996: `DLLPathEx` resolves to a real `msmapi32.dll` under the Click-to-Run `root\VFS`
tree, Office is x64 and PowerShell is a 64-bit process, so Extended MAPI loads and the bitness
matches. `DLLPath` being an unresolvable bare filename beside it is the **healthy** shape on
Click-to-Run, not a fault. All of that is still correct - and every bit of it was true on the
machine where `MAPIAdminProfiles` then failed. **It proved the DLL resolves. It did not prove the
interface is reachable**, and nothing short of calling it would have.

**`New-OutlookProfile.ps1 -Preflight` still exists and now checks the route that shipped**: the
Office hive, the `Setup` key, the profiles already present, the current `ImportPRF` value, whether
`FirstRun`/`First-Run` are absent, and whether Outlook is running. It reads only - no COM call and
no MAPI call, because a preflight that could itself start Outlook, or itself hang, would be the
fault it is checking for. Run it first; it costs nothing and needs no checkpoint.

**The guard that keeps these off the wrong machine.** Every one of them refuses unless the session
is logged on as `vmadmin`, the guests' autologon account (§2). It is not silenceable by a flag:
the only way past it is `-ExpectedUser <name>`, which is a thing nobody does by accident. The
second Windows account of `Docs/live-tier-on-the-vm.md` §2.4 will need exactly that.

**Until 2026-09-24, "every one of them" was not true.** `guest/Rename-OutlookStore.ps1` - whose
banner claimed an identity check it did not have - `guest/Set-AccountWizardClassic.ps1` and
`guest/Set-OfficeFirstRunSuppressed.ps1` wrote with no guard at all; run on the maintainer's
workstation, the first renames a real mailbox's store. All three now call it before anything
else, and on the workstation each refused with every registry key it names unchanged, last-write
time included, and no Outlook COM object requested. **`Tools/Checks/check-testbed-references.ps1`
check 9** now fails the build when a guest script that writes does not call the guard, or calls it
after its first write. The four writers outside that change - `guest/Build-Corpus.ps1`,
`guest/Complete-FirstLogon.ps1`, `guest/Measure-SweepCost.ps1` and
`guest/Register-InteractiveTask.ps1` - were declared in the check by name and guarded later the same
day, each refusal proven on the workstation the same way, so the check's declared list is empty and
it enforces every writer it recognises. `Complete-FirstLogon.ps1` carries a restated guard, because
the answer volume carries it alone. The list stays a ratchet: adding an entry is a visible edit.

### 4b-i. `ImportPRF` could rebuild the profile at every Outlook start - Outlook clears it, and it is cleared anyway

**Read this before building a corpus on a profile made by `New-OutlookProfile.ps1`.** It is a
data-shaped hazard on a machine whose entire purpose is a 20,000-item corpus that takes about
thirteen minutes to rebuild.

`ImportPRF` is a registry value under `HKCU\...\Outlook\Setup`. Outlook reads it **at every
start**, and the `.prf` this project writes carries `OverwriteProfile=Yes` - which is correct for
a rebuild, because it is what makes a repeat import converge instead of producing a
`Backup Of <name>` profile.

**WHETHER OUTLOOK CLEARS THE VALUE AFTER PROCESSING IT: MEASURED - IT DOES, WITHIN ~5 s.** On
`OAI-UNINDEXED`, 2026-09-24, Office 16.0.17932: sampled every 5 s through a plain first start and
through a `/PIM` first start (`guest/New-OutlookProfile.ps1` imports), and again through the tier
import of the §1 rehearsal (`guest/New-TierProfile.ps1`), the value was gone at the first sample
each time, with the new profile already listed. The tier profile built on 2026-09-15 had already
answered it after the fact: set at 19:54:37, imported at 19:54:43, absent ever since, while
nothing in the repository or the scratch that drove that guest removes it. This used to read
"unknown - nothing in this repository has ever checked".

**What it would have cost if it had not**, which is why it is still guarded: every later Outlook
start would re-import the file and REBUILD the profile from it (`OverwriteProfile=Yes`). No
`.pst` would be deleted - nothing here deletes a data file - but a store attached or filled after
the import would **stop being part of the profile**; on the corpus guest, a corpus that has
apparently vanished, and a rebuild.

**Cleared anyway, with nothing to remember** (the maintainer's call: do not make the protection
depend on the answer, or on a flag). `New-OutlookProfile.ps1 -Verify` and `New-TierProfile.ps1
-Verify` each remove a lingering `ImportPRF` that names their own `.prf` - only once First-Run is
back, because removing it before Outlook has read it cancels the import - and
`guest/Build-Corpus.ps1` refuses to build while one is set, `-SkipPreflight` or not. The old
manual step, `.\New-OutlookProfile.ps1 -ClearImportPrf -Execute`, still exists and is no longer
part of the build (§1 step 5).

### 4b-ii. Where the evidence is

The findings behind all of this, with every claim labelled Microsoft-documented,
community-reported, guest-measured or inferred - and a list of what could **not** be established -
are in `Docs/research/profile-automation-research.md`. Read its §1 table first: it summarises the
answer per capability, and it now carries the measured-broken marker on the rows that named MAPI.

---

## 4c. Every live run opts in - for that run, on its own machine

**No `Category=Live` test starts unless the run sets `OUTLOOKAI_LIVE_OPT_IN` to the computer name
of the machine it runs on.** Decided 2026-09-24, after a targeted `dotnet test` whose name filter
lacked `Category!=Live` selected three live tests: they failed only because that worktree had no
settings file, and the same command in the main checkout would have run them - writes included -
against the maintainer's real mailbox. A settings file is permanent, so it cannot be what says a
run is MEANT to reach a mailbox; the opt-in says that, once per run. It is checked first thing in
`LiveTestSettings.Load()`, which every live fixture starts with, and `T1/LiveRunOptInTests`
proves from the compiled code that no live class - the stdio tier's included - can start without
it.

**On a test guest, a live run is ONE call** (2026-10-03), the guest counterpart of
`host/Invoke-TestsOnBuildVm.ps1`:

```powershell
pwsh -File Testbed/host/Invoke-LiveTierOnGuest.ps1 -VMName OutlookAI-Indexed                # this checkout's HEAD, the guest's whole derived filter
pwsh -File Testbed/host/Invoke-LiveTierOnGuest.ps1 -VMName OutlookAI-Unindexed <commit-or-branch>
pwsh -File Testbed/host/Invoke-LiveTierOnGuest.ps1 -VMName OutlookAI-Indexed -FilterSuffix '&FullyQualifiedName~LiveShowMeTests' -SkipHubReset
pwsh -File Testbed/host/Invoke-LiveTierOnGuest.ps1 -VMName OutlookAI-Indexed -GreenCheckpoint CP-19C-LIVE-GREEN
pwsh -File Testbed/host/Invoke-LiveTierOnGuest.ps1 -Kind Unindexed                       # whichever unindexed guest is free (2026-11-17)
pwsh -File Testbed/host/Invoke-LiveTierOnGuest.ps1 -Kind Unindexed <commit> -WithAddIn -FilterSuffix '&FullyQualifiedName~LivePaneTests'   # the tested commit's add-in on the guest (2026-11-18)
pwsh -File Testbed/host/Invoke-LiveTierOnGuest.ps1 -Kind Unindexed -SignatureSettings GroupPolicy   # a signature policy set before Outlook starts (2026-11-18)
pwsh -File Testbed/host/Invoke-LiveTierOnGuest.ps1 -Kind Indexed -ReleasedServer v3.1.0.325 -FilterSuffix '&FullyQualifiedName~LiveWindowPlaceMeasurementTests.Released'   # a released server beside the tested commit's (2026-12-21)
```

**`-WithAddIn` puts the tested commit's add-in on the guest** before Outlook starts (Q168 (b), 2026-11-18): a
guest's checkpoint holds the add-in of the day it was made, which is all the tests that read the add-in's
registry state need, but not the ones that drive the add-in itself - `T2/LivePaneTests`. It builds the add-in
on this host through `host/Publish-AddInPayload.ps1`, with its Q81 guards, installs it as the guest's default
task, elevated, starts it once NOT elevated to `ADDIN-READY`, and writes `.tested-addin`, holding the commit,
into the suite's source folder, which the next run's swap renames away; `LivePaneTests` runs only where that
file is, and elsewhere prints a PROVED NOTHING line. A frozen-clock guest only; about three minutes more.

**`-SignatureSettings GroupPolicy`, `Preference` or `PreferenceNoOwnNew` makes a signature setting before
Outlook starts, and `NoSetting` makes none, as the control** (2026-11-18, Q200 (a), Q201 and Q156 (d)):
Outlook reads an administrator's policy, a default
deployed in its general mail settings and an account's own defaults when it starts, and the suite runs NOT
elevated, where `HKCU\Software\Policies` cannot be written. Between the frozen-clock guard and Outlook's
start the runner runs `guest/Set-SignatureSettings.ps1 -Execute` elevated, in session 0: Group Policy's
`NewSignature` and `ReplySignature` (or the same two in `Common\MailSettings`), the test signatures they
name and the hub account's own defaults, made through the shipped `manage_signature`; the run stops unless
it says `SET`. The run is then narrowed to `T2/LiveSignatureSettingsTests.SetBeforeOutlookStarted_WhatOutlookInserts...`,
which reads what Outlook itself inserts in a new mail, a reply and a forward and holds OutlookAI to the
same, told the scenario in `OUTLOOKAI_LIVE_SIGNATURE_SETTINGS`. With `-SignatureDialog` as well, the guest task
reads Outlook's own Signatures dialog before the suite instead, with `guest/Measure-SignatureDialog.ps1` -
whether its default boxes, its signature list and its buttons are open - closes it as Cancel does, and the run
is narrowed to `..._TheSignaturesDialog...`, told the reading in `OUTLOOKAI_LIVE_SIGNATURE_DIALOG`, which is
fetched with the results (Q156 (d), 2026-11-18). Never both in one run: opening the dialog under a setting
rewrites the accounts' own defaults, which the insert test must not meet. The checkpoint restored at the end takes
the setting away, so the step runs only from a frozen start, and is refused on the Exchange VM, with
`-GreenCheckpoint` and with `-Filter`. Runbook section 4.14.

**`-SearchServiceRequests` lets a live test put Windows Search into a state on purpose** (2026-12-26, question
260): the suite runs NOT elevated and may not stop the service or throw the index away, so before the suite the
runner starts `guest/Serve-SearchServiceRequests.ps1`, which does it when a test asks by file
(`T2/LiveSearchTruthMeasurementTests`, `Docs/research/q260-search-truth/`). From a frozen checkpoint only, which the
restore at the end brings back whole, and never on the Exchange VM. It can also freeze the processes that read mails for the
index, as a reader that hangs would stand still, end them or the service in the middle of their work, as a crash, a power cut or a shutdown
would, and fill the disk. The measurements take hours and run one part at a time, with `-FilterSuffix`: a run without the option
writes a NOT RUN line for each and passes them by.

**`-ReleasedServer <tag>` puts a released version's MCP server beside the tested commit's** (2026-12-21), for a
fault somebody reports in the release they run: the suite drives that server over stdio on the same Outlook and
with the same readings as the commit's own, so the two can be compared, and a fix shown against the release it is
for. The runner builds the tag in a tree of its own, for the target framework that tree's project names
(`host/Publish-GuestPayload.ps1 -Only McpServer -Framework`), expands it into `C:\OutlookAI-Q5\released-server`,
and names the exe and the tag to the suite in `OUTLOOKAI_LIVE_RELEASED_SERVER` and
`OUTLOOKAI_LIVE_RELEASED_SERVER_REF`. A test that needs it writes a NOT RUN line in a run without the option. The
tagged items such a server makes are the live tier's own - every tool call carries the tag and the run's marker -
but the write guards are the release's, so the option is refused on the Exchange VM, whose mailboxes are real, and
with `-HuntFirstChance`.

**`-Kind Indexed` or `-Kind Unindexed` takes whichever guest of that kind is free** - the source or its
clone (`OutlookAI-Indexed3`, `OutlookAI-Unindexed3`; `host/TestbedPool.ps1`), the clone only while the host
has its 12 GB and 16 GB more available - chosen once the payloads are built, when the run needs it, and
run from and rested on that guest's frozen checkpoint. A clone is its source copied at the source's
frozen checkpoint, under the same name: the same stores, settings (rendered from the source's
`liveTestSettings` section), opt-in (`OAI-INDEXED` or `OAI-UNINDEXED`) and frozen record
(`host/Set-GuestClockFrozen.ps1 -Verify` checks a clone against its source's). The leases are taken in one
step with reading them, so two runs never take one guest. `-VMName` names one guest, a clone included.

It waits at the gate first - the pause switch and the load limit, section 5b - and again on every
turn of its wait for a guest; builds the commit's payloads and the guest's settings on this host
- the NuGet packages from the store it shares with the build-VM runner, `host/PackageFeedStore.ps1` -
before it touches the guest (uncommitted changes are not in the run, and it says how many it left
out); waits for the guest's lease and never takes over one somebody else holds - in the testbed's
queue, asking Hyper-V nothing while it waits (`host/TestbedPool.ps1`); restores the guest's
checkpoint and stages the
payloads, the settings and the commit's `guest/` scripts; builds the suite there and proves it TEST-READY,
once a run since 2026-12-28 - the suite's own command then says `--no-build`, and a second look in a new
session comes only when that proof installed the SDK or did not find it on PATH; then - from a
FROZEN checkpoint, its default since Q130 (a) - runs `host/Set-GuestClockFrozen.ps1 -Verify`, stops
unless it says `FROZEN`, and starts Outlook NOT elevated on the tier profile as step 9a would have
left it, or from any other checkpoint restarts the guest gracefully and runs step 9a; runs the suite exactly as the paragraphs below
describe - `-RunLevel Limited`, the opt-in inside the task's script, the guest's derived filter;
fetches the TRX file, the console and VSTest's logs and counts OUTLOOK.EXE crashes - and, since 2026-10-04,
fetches every full crash dump Windows Error Reporting wrote into `dumps\<guest>\` and puts
`host/Read-CrashDump.ps1`'s first look at it in the summary (the dumps are armed after the restore at every run,
by `guest/Set-OutlookCrashDumps.ps1`; `-ProveCrashDumps` proves them first; runbook section 4.6) - and, since
2026-11-18, WER's own report of each OUTLOOK.EXE crash: its event 1001 in `guest\crash-events.log` and the
files of its report folder in `wer\<guest>\` (runbook section 4.15); a fetch that fails is tried again over a
new connection while the run's lease lasts, half an hour, and every session to a guest whose opening fails is
opened again for up to three minutes (`Open-TestbedSession` in `host/TestbedPool.ps1`; 2026-12-28); with `-HuntFirstChance`, and only then, a
debugger on every OUTLOOK.EXE (`guest/Watch-OutlookFirstChance.ps1`) while the suite repeats the tests the
crashes of 2026-11-18 struck in, up to `-HuntRounds` rounds in `-HuntMinutes` minutes (runbook section 4.15); and then, on
every path, restores the resting checkpoint, stages the settings on it, SAVES the guest and releases
the lease. The exit code is the verdict - 0 pass, 1 a test or a safety proof failed, 2 the commit
did not build or stage, 3 not tested, 4 refused, which a run is too when Hyper-V has none of its guests or
not their checkpoint; a question Hyper-V does not answer is no refusal, and is asked again on the next turn
(2026-12-28) - and `summary.txt` and `summary.json` in
`.work\guest-live-runs\<run>\` say why, and how many of the passed tests did their work, wrote NOT RUN or PROVED
NOTHING, and which (2026-12-28). A run that passed drops its payloads, feed, add-in build and build
trees, about 1.1 GB; one that did not keeps them, as section 1c says. When one crash left several dumps -
the hunt's debugger writes one at the first chance and one at the second, and WER one of its own - the
first is kept, with the reading of all three: it holds the process as it was at the fault, before any
handler ran, and the later two hold the same process after Windows had unwound it. The suite's own safety proofs are verdicts there: an
artifact sweep that reports a tagged item left, a census failure or an Outlook crash fails a run
whatever its tests did, and on a full run - no `-Filter` or `-FilterSuffix` - a sweep or a census
that never reported fails it too. It runs nothing on this workstation and refuses the build VM and
every other machine. Run it in the background or with a timeout of an hour or more; a full run of
the indexed guest takes about 40 minutes. What it does, step by step, is what follows.

**Its default checkpoints are the FROZEN ones (Q130 (a), decided by the maintainer 2026-10-03):**
`testbed.json`'s `frozenClocks` names them - `CP-24C-FROZEN-CLOCK` on `OutlookAI-Indexed`,
`CP-18B-FROZEN-CLOCK` on `OutlookAI-Unindexed` (since 2026-11-18, the .NET 11 SDK beside .NET 10's
10.0.401, made from `CP-22C` and `CP-16B`, which the password flag below had made on 2026-11-17 and
which stay for the branches still on .NET 10 - runbook section 4.12) - each with time synchronisation off and its clock
standing just after the guest's test data was built, so every run starts at that same instant and
the data is never older than it was on the first run. A run from one never restarts the guest and
never runs step 9a: a restart brings the clock back at the real date - `host/Restart-Guest.ps1`
refuses a frozen guest - and the restore has already put the hub back as it was built and wiped
every artifact. Instead, between staging and the suite, `pwsh -File Testbed/host/Set-GuestClockFrozen.ps1
-VMName <guest> -Verify` must say `FROZEN`, exit 0: time sync off, the guest restored from the recorded
checkpoint, its clock within the minutes the record allows - and then Outlook is started NOT elevated on
the tier profile, `guest/Start-OutlookUnelevated.ps1 -Profile OutlookAI-Tier` over PowerShell Direct:
the state step 9a used to hand the suite over in, without its rebuild (the frozen checkpoint holds
Outlook closed, so that staging can swap the commit in). `-Checkpoint <an unfrozen one>` still runs
the old way, restart and 9a included; `-RestOnGreen` from a frozen checkpoint is refused, because the
green checkpoint would stand a run later than the recorded instant. By hand, the order is the same:
restore the frozen checkpoint, stage, the guard, Outlook NOT elevated, the job below. `Docs/live-tier-on-the-vm.md` section
4.5 is the record of both guests' first frozen runs.

On a guest, the tier runs through `guest/Register-InteractiveTask.ps1` (session 0 cannot finish
starting Outlook), **at `-RunLevel Limited`**, and the opt-in goes INTO the script it is handed,
right before `dotnet test`. On a frozen guest, run it straight after the guard above; otherwise
straight after step 9a: `guest/Reset-HubPopulation.ps1` ends by
leaving Outlook running on the tier profile NOT elevated - the level this run needs - and prints
this guest's opt-in value and filter. If anything since may have started an ELEVATED Outlook,
restart the guest (`host/Restart-Guest.ps1 -VMName <guest> -Execute -CancelLogonPrompt`) and run
step 9a again. Then, on the guest:

```powershell
.\Register-InteractiveTask.ps1 -RunLevel Limited -TimeoutSeconds 7200 -Script @'
$env:OUTLOOKAI_LIVE_OPT_IN = 'OAI-INDEXED'   # THIS guest's computer name - $env:COMPUTERNAME prints it
Set-Location C:\OutlookAI-Q5\src
dotnet test McpServer\OutlookAI.McpServer.Tests\OutlookAI.McpServer.Tests.csproj -c Release --filter "Category=Live&Requires!=DelegateStore&Requires!=CachedExchange"
'@
```

`C:\OutlookAI-Q5\src` is where step 8b expands the source, and `-c Release` is the tree its
`-Verify` already built (without it `dotnet test` builds a second, Debug, tree beside it); the
filter is the runbook's (`Docs/live-tier-on-the-vm.md` §4, which points here rather than keeping a
copy of these lines) - on `OAI-UNINDEXED` it also carries `&Requires!=SearchIndex`, and step 9a
prints the right one for the guest it runs on. Both are derived, not typed: `T2/LiveRunFilters.cs`
computes them from the capability vocabulary, and `T1/LiveTierInventoryTests` fails the build if any
copy here, in the runbook or in `guest/Reset-HubPopulation.ps1` stops short of them. Since Q74 (C1) they
exclude `CachedExchange` as well as `DelegateStore`: both are things only an Exchange profile has.

**Why `-RunLevel Limited` - decided 2026-09-24.** Without it the task runs ELEVATED (the default,
kept for the installers that need it), and so does the Outlook the suite starts - and an elevated
Outlook never feeds Windows Search: no crawl-scope rule, no item pushed,
`Store.IsInstantSearchEnabled` False (`Docs/live-tier-on-the-vm.md` section 8 item 22). Every
index test that creates an item and waits for the index to show it would wait forever, and read it
as a slow indexer. The product itself runs non-elevated by design (`ComGateway.cs`, S8), and COM
does not attach across integrity levels, so **the suite and the Outlook it drives must share one
level**: the suite attaches to the Outlook it finds, or starts one at the task's own level when none
is running. `Register-InteractiveTask.ps1` WARNS when an `OUTLOOK.EXE` at the other level is already
running, and a Limited job whose token comes up elevated anyway (UAC off) REFUSES - none of it runs,
exit 4. **A job at the default level that starts Outlook over COM leaves it ELEVATED.** Step 9a's
script is one - its corpus tool runs in that task - which is why it quits the Outlook its build used
and starts the tier's own through `guest/Start-OutlookUnelevated.ps1` before it hands over; anything
else run between 9a and this run that starts Outlook needs `-RunLevel Limited` too, or a restart and
9a again. **On `OAI-INDEXED` step 9a itself runs at `-RunLevel Limited`** (since 2026-10-03; it refuses
to `-Execute` elevated where the hub is indexed): every Outlook start on that guest is NOT elevated,
the rebuild's own included, and it starts both directly at its own level -
`.\Register-InteractiveTask.ps1 -RunLevel Limited -TimeoutSeconds 3600 -Script "& 'C:\OutlookAI-Q5\Reset-HubPopulation.ps1' -Execute"`.

**Nothing in the live tier needs elevation** - audited 2026-09-24, and again on the tree after
populations v2, against every live fixture and test, the product code they drive and the add-in
inside the Outlook they drive: no HKLM write (the three HKLM touches are reads - `HealthReporting.cs`
reads WSearch's start type and Outlook's App Path, the add-in's `McpRegistrationService.cs` the .NET
install location; `LiveRunOptIn.cs` reads the machine environment), every registry write is HKCU
(`LiveUiSearchBackendTests.cs`, `ProfileAccountEntries.cs` behind `manage_signature`, and the
add-in's own settings), every child process - the MCP server over stdio, the COM host, the
tripwire's re-run - inherits the task's level, every file written sits under `%TEMP%`,
`%APPDATA%`, `%LOCALAPPDATA%` or the source tree itself (the build, and the screenshots
`LivePhase3Fixture.cs` and `LivePhase4Fixture.cs` put beside the test project), no service is
started, stopped or reconfigured, no performance counter is read anywhere in the repository, and
the count tripwire and the artifact sweep are COM reads and COM deletes. What
the audit found instead is things that need the SAME level as Outlook: the COM attach by ProgID
(`LiveOutlookTestMailer.cs`, `OutlookComSession.Connect`), a `WM_CLOSE` posted to Outlook's window
(`LiveDisconnectRecoveryTests.cs`) and the compose-window moves (`ComposeSurface.cs`) - window
messages across integrity levels are dropped by Windows (UIPI). Measured on `OAI-UNINDEXED` the same
day: the default gave the job `High Mandatory Level`, `-RunLevel Limited` gave `Medium Mandatory
Level`; at Limited the suite's source tree rebuilt from scratch (`--no-incremental`, 0 errors - the
guest's `C:\OutlookAI-Q5` grants Authenticated Users Modify) and `--list-tests` discovered the live
tests; and the same Limited job re-run from an elevated shell refused with exit 4.

Three rules for the opt-in, each refused with a message that says why:

* **The value is the computer name, not "1" or "true"**, so an opt-in carried to another machine -
  a copied script, a roaming profile - opens nothing there. Spell it out rather than pasting
  `$env:COMPUTERNAME` into a script you might run somewhere else.
* **Set it in the session, for the run.** A value saved with `setx`, or in System Properties, is
  refused even on its own machine: it would open every later run there, the accidental ones
  included. Do not put it in a PowerShell profile either - nothing can detect that, and it defeats
  the point the same way.
* **It changes nothing else.** It says a live run was intended; it makes no test read-only and
  chooses no tests. **The maintainer's workstation is read-only for live tests, always** (AGENTS.md,
  Mailbox Safety); since Q74 that is enforced in code by the machine's declared profile, not by this
  variable - section 4d.

Without the opt-in, every live collection fails at its fixture with `LIVE TEST REFUSED` and nothing
touches Outlook. `--list-tests` still discovers everything without it, because discovery never
builds a fixture.

**Two lessons from the run of 2026-08-18 that was stopped as "hung":**

* **Never call a live run hung without `--logger "console;verbosity=normal"`.** At the default
  verbosity a healthy run and a wedged one print byte-identical output: that night two "hangs" were
  healthy runs killed early - the full tier takes about 27 minutes, and passed 107 of 107 under
  `--blame-hang` once left alone.
* **A stopped run has no teardown sweep.** Whatever its last test created stays in the mailbox, so
  stopping a run is a mailbox decision as well as a time one. That run left seven tagged items in a
  real hub (six drafts, one Outbox item). By 2026-10-03 both folders were empty, checked read-only;
  what removed them is not recorded - most likely the sweep of the next full run, before Q72 made
  that machine read-only.

## 4d. The maintainer's workstation runs NO live test (Q116 (a), since 2026-10-03)

**No live test runs on the maintainer's workstation - read-only or not.** Decided by the maintainer
2026-10-03 (Q116 (a)), once the Exchange VM had run the Exchange tests green (§4e). Enforced in code,
by the machine's profile and nothing else: the workstation's settings declare no `machineProfile`,
which reads as `Production`, and `LiveTestSettings.Load` refuses a Production profile outright -
`LiveTestSettings.RefuseTheWorkstation`, called after the opt-in gate and the parse and before any
fixture censuses a store, attaches to Outlook or starts an MCP server (`T1/LiveRunOptInTests` pins
both the call and the refusal). The opt-in's own refusal says the same. **Never edit the
workstation's settings file to get past it, and never declare it `Portable` or `ExchangeGuest`.**

**What it replaced.** From Q72 (2026-09-24) to Q116 the workstation ran only the live tests that
need an Exchange profile, read-only, under four guards that stay as the floor beneath the refusal -
so a Production profile that ever got past `Load` would still write nothing: the `Writes=Nothing`
trait, proven per method from the compiled code by `T1/ReadOnlyLiveTestTests` (layer 1); a write
allowlist that refuses EVERY store on any profile but `Portable`, the test mailbox included, so an
in-process write throws `READ-ONLY MACHINE` (`T2/LiveWriteAccess.cs`, layer 2); an MCP client that
refuses, before sending, every tool not classified read-only in `T3/McpToolWriteClassification.cs`
(layer 3); and no bounded re-run from the count tripwire (A1). Those tests run on the Exchange VM now.

**Releases.** The live tier is not a release gate; a short manual check of the Exchange-only WRITE
paths no automated test reaches is, by hand: `Docs/release-manual-checks.md`.

## 4e. The Exchange VM: the write run in its test account (since 2026-10-08), and the read-only run

**Since 2026-10-08 `OutlookAI-Exchange` writes - in its dedicated test account, and nowhere else.**
The maintainer's test account, *"the account you can use extensively for tests"*, joined the VM's
profile that day (§1d, E12). Its settings declare `machineProfile`
`ExchangeTestAccount`, and the Phase 2 write-safety design of runbook §4.4 is built in code for it:

- **The hub is the test account, and nothing else may be written.** The Exchange VM's mailbox, real
  mail, is a declared bystander: the count tripwire censuses it item by item - an untagged item
  leaving it fails
  the run, new mail arriving is noted - and `StoreWriteAllowlist` grants the hub alone, no identity
  draft anywhere (`LiveStoreWriteGuard.Build`; `LiveTestSettings.Validate` refuses a file that leaves a
  store undeclared).
- **Mail goes to the hub itself and nowhere else** (Q110; the VM has internet). `RecipientAllowlist` is
  asked by the test helpers (`LiveOutlookTestMailer`'s self-send), by the in-process product - every
  fixture's `MailService` runs over `LiveGuardedOutlookSession`, which checks every draft's To, Cc and
  Bcc and, the moment before a send, the draft's own recipients - and by the test-side MCP client
  (`StdioHubOnlyGate`, posture `WritableHubOnly`) before every write-capable tool call.
- **Every item a run makes carries the tag and the run's marker**, and touches only its own: the host's
  runner makes the marker (`oair` and the UTC start to the second), records it in
  `C:\OutlookAI-Testbed\exchange-runs\ledger.jsonl` before the suite starts and hands it in;
  `LiveRunMarker.RequireRecordedOnExchange` refuses a run without one. A reply, reply-all, forward,
  update, discard, move, archive, open or send is refused unless its item is in the hub and carries the
  tag and this run's marker - a reply, a reply-all and a send also only when its sender and every
  recipient are the hub (`LiveRunItemCheck`).
- **The sweep takes back only a recorded run's items.** It removes leftover test folders, deepest first
  and only when every item in them is tagged, and purges the hub by the tag AND this run's marker, then by
  each marker of an earlier run in the ledger - an aborted run's leftovers go with the next run, never by
  a subject pattern. Every delete finds the item by its subject and deletes it
  by its EntryID only when the subject carries both strings; Deleted Items is swept last, so a deleted
  test item is purged from there too; self-sent copies are swept from Sent Items and the Inbox after the
  existing stable-zero wait for late deliveries. Before the run, a tagged item in the hub of NO recorded
  run refuses the run (`HubLeftovers`): nothing would delete it.
- **Then the mailbox as the server holds it** (2026-12-28; `T2/ServerCopySweep.cs`). Outlook shows the
  VM's own copy of the mailbox, and on 2026-12-28 the server held a mail in the Outbox and a test folder
  that the copy did not show. So the reading before a run and the sweep after it also
  open the hub on the server, through a MAPI session of the test process (`T2/MapiMailbox.cs`), and the
  sweep deletes there by the same rule: the tag AND a recorded run's marker, and test folders once empty.
- **The sweep judges the hub.** A store nothing may write to may keep the tagged items it held before
  the run (`LiveArtifactBaseline`), reported as `preExisting` and left alone; one more, or one fewer,
  fails the run - unless the one fewer is a removal the maintainer confirmed by its EntryID
  (`ConfirmedRemovals`, below). The bystander's one leftover from the workstation years is reported so:
  since 2026-11-18 it sits in the bystander's Deleted Items (Q138, TODO.md).
- **Populations are built by the run and removed by it.** No generated or hand-curated population is
  kept in the test account: every test that needs mail seeds its own tagged items and sweeps them, and
  the tests that need the guests' curated probe population (`Requires=ProbePopulation`) are filtered
  out. A permanent tagged population would read as a leftover to every zero-artifact proof, and its
  corpus tag is one `T2/LiveExchangeHubArtifactTests` refuses in a real mailbox.

**The run is one call** - the guests' runner, which on this VM restores NO checkpoint: it resumes the
VM as its last run left it, because a restored .ost is older than the server (`-Checkpoint <name>`
restores one, restarts Windows and sets the .ost files aside first). It stages the commit with Outlook
left running - or, when Outlook is not running, brings Defender's signatures up to date and starts it
NOT elevated, at least 240 s after the boot, closing Office's activation wizard (§1d, item 7) - runs
`host/Invoke-ExchangeSignIn.ps1 -Mode Preflight`, which looks at the network first (§1d, item 8), records the marker and runs the suite:

```powershell
pwsh -File Testbed/host/Invoke-LiveTierOnGuest.ps1 -VMName OutlookAI-Exchange [<commit-or-branch>]
```

Its filter is `Category=Live&Requires!=LocalSignatures&Requires!=DelegateStore&Requires!=GeneratedPopulation&Requires!=IdentityAccount&Requires!=ProbePopulation&Requires!=PstStore&Requires!=ConfirmedLeftover&Requires!=SharedMailbox`
(`LiveRunFilters.ExchangeTestAccount`, pinned by `T1/LiveTierInventoryTests`): the broadest the VM can
honestly run - every live test, read and write, except those that write a signature or touch an
account's default one (`LocalSignatures`: until it is measured whether this Office roams signatures,
Q147 R1, decided by the maintainer 2026-11-17 - and the test-side MCP client refuses `manage_signature`
here outright), a delegate store (which this profile has none of: they run in the second one, below), the PST guests'
generated population or their curated probe population (the test account holds neither), an identity
account (the other mailbox is a bystander) or a data file - and never the one-off removal of the
bystander's confirmed leftover (`ConfirmedLeftover`, Q138), which runs only when named, below. The
add-in's tests run: it is installed (E14). Before the baseline census the tripwire proves the hub's name is the test account's own store
and that the automapped online entry of the same mailbox is neither watched nor a bystander
(`T2/LiveMailboxIdentity.cs`). The runbook's §4.4a records what it found.

**Office's grace, and the write tests (decisions 206 and 220).** Office on the VM was never activated,
and past its 30-day grace Outlook there creates no item through its object model: on 2026-11-17 every
test that seeds a mail or makes a draft failed at its first item. The grace was re-armed with Office's
own `OSPPREARM.EXE` on 2026-11-18 (206 (a)) and on 2026-12-15 (220 (a)): 30 days, to about 2027-01-14,
one re-arm left (runbook §4.4a), and after it a volume key that the maintainer supplies (220 (c)).
**The runner reads the licence on every run** (220 (a)), after the preflight, with the query of
`MEDIA.md`: the summary's `licence` line gives the days left, the day the grace ends and the re-arms
left, and summary.json's `officeLicence` the same. Past the grace a run keeps to the tests that write
nothing - its filter with `&Writes=Nothing`, for the derived one
`Category=Live&Requires!=LocalSignatures&Requires!=DelegateStore&Requires!=GeneratedPopulation&Requires!=IdentityAccount&Requires!=ProbePopulation&Requires!=PstStore&Requires!=ConfirmedLeftover&Requires!=SharedMailbox&Writes=Nothing`
(`LiveRunFilters.ExchangeTestAccountWritesNothing`) - and its first line says NARROWED BY OFFICE'S
LICENCE. A licence it could not read - no row, as while the licensing service starts - leaves the filter
as it is, and the line says NOT READ. To re-arm: a lease, then, over PowerShell Direct (elevated),
`& 'C:\Program Files\Microsoft Office\Office16\OSPPREARM.EXE'` - "Microsoft Office rearm successful." -
and, if the grace had run out, Outlook restarted with `host/Restart-Guest.ps1 -Execute`; then a
checkpoint, made the resting one (E15, E17). `SoftwareLicensingProduct.RemainingAppReArmCount` is the
count.

**A mailbox that is not one of the user's own accounts (since 2026-12-28, runbook §4.21).** The real
mailbox has Full Access to the test account's, so in a second Outlook profile that holds only the real
mailbox's account the test account's mailbox opens as somebody else's. Two runs: `-SharedMailboxSeeds`
puts eight tagged mails in the test account and leaves them there, and `-SharedMailboxName '<its
display name>'` makes the second profile, `OutlookAI-Shared`, signs the real mailbox in on it and runs
the six `Requires=DelegateStore` tests and the measurement of what Outlook itself puts in a reply there
(`Category=Live&(Requires=DelegateStore|Requires=SharedMailbox)&Requires!=Transport`), with every
write refused in every mailbox. The VM then stands on the second profile, and the next ordinary run
names `-Checkpoint` to bring the first one back; its sweep takes the eight mails.

**The one write the bystander ever gets: its confirmed leftover (Q138, Q219).** The maintainer
confirmed the one tagged item the workstation years left in the bystander's Sent Items by its EntryID
(Q138, 2026-11-18). A run that day moved it to the bystander's Deleted Items, where Delete() on the copy
the move handed back did not purge it (runbook §4.4a); its new EntryID was read on 2026-12-15 and pinned
on his go of that day (Q219 (a)). `T2/LiveConfirmedLeftoverTests` purges it through
`LiveOutlookTestMailer.RemoveConfirmedLeftover`: the item selected by its long-term EntryID - pinned in
`T2/ConfirmedLeftover.cs` by its SHA-256, so the repository holds no identifier of the real mailbox - AND
its exact tagged subject; only on the `ExchangeTestAccount` profile, only in its one declared bystander and
only from Deleted Items; opened afresh from the folder's own table, its parent proven, deleted, and read
back: no row left with its subject, and Deleted Items one item lighter. The count tripwire censuses the
bystander around it; Deleted Items is a folder it counts and never fails a departure from, so the
read-back is the proof there, and the removal is recorded (`ConfirmedRemovals`) only once it reads back
gone. The same purge runs on items of the run in the test account's Deleted Items in every write run
(`T2/LiveDeletedItemsPurgeTests`), beside the sequence that did not purge. No derived filter selects the
one-off (capability `ConfirmedLeftover`); it runs only when named:

```powershell
pwsh -File Testbed/host/Invoke-LiveTierOnGuest.ps1 -VMName OutlookAI-Exchange -Filter 'Category=Live&Requires=ConfirmedLeftover'
```

On 2026-12-15 it purged the item, after the trial had reproduced run 10's failure in the test account and
cured it there: read back gone, Deleted Items one item lighter, the bystander with no tagged item left and
every other folder of it unchanged (runbook §4.4a, runs 11 and 12). Run again, it finds nothing and writes
nothing.

**The read-only run (Q108 to Q111), for a settings file that declares `ExchangeGuest`.** Before
2026-10-08 the VM's one mailbox was also its hub, and it ran only tests that write nothing. That
profile is unchanged and stays read-only for good, so no settings file of that shape - whose hub is
the real mailbox - can gain a write: it refuses every in-process write and every write-capable MCP tool
exactly as the workstation's profile did (layers 2 and 3 above), its filter selects only
`Writes=Nothing` carriers (layer 1), and because its one mailbox is also its hub, the tripwire censuses
that hub item by item (`LiveStoreCountTripwire.ExemptHub`) - an arrival is noted, a departure fails.
With a lease (§5b), once `host/Invoke-ExchangeSignIn.ps1 -VMName OutlookAI-Exchange -Mode Preflight
-RepoRoot <main checkout>` has exited 0: Defender's signatures current, so the Object
Model Guard does not stall the run (§1d, item 4), and the account still `SIGNED-IN` (if not:
`-Mode Reauth`). Then, on the guest:

```powershell
.\Register-InteractiveTask.ps1 -RunLevel Limited -TimeoutSeconds 3600 -Script @'
$env:OUTLOOKAI_LIVE_OPT_IN = 'OAI-EXCHANGE'
Set-Location C:\OutlookAI-Q5\src
dotnet test McpServer\OutlookAI.McpServer.Tests\OutlookAI.McpServer.Tests.csproj -c Release --filter "Category=Live&Writes=Nothing&Requires=CachedExchange&Requires!=DelegateStore"
'@
```

The filter is DERIVED, not typed - `LiveRunFilters.ExchangeGuest`, and `T1/LiveTierInventoryTests`
fails the build if this copy or the runbook's stops matching it: the cached-Exchange tests that carry
`Writes=Nothing`, and none that needs a delegate store, which run in the second profile (above).
Every test needing Exchange must carry `Writes=Nothing` (`EveryExchangeOnlyTest_DeclaresWritesNothing`),
so a test that needs Exchange and may write is a test nobody can run before Phase 2 - a decision to
make out loud, not a test to keep. Settings: `host/New-LiveTestSettings.ps1 -VMName OutlookAI-Exchange`
renders them under the Exchange VM's own rules (one store, the hub; no delegate, bystander,
population, probe term, corpus or sink).

**What it selects, and what it found on 2026-10-03** (runbook §4.4): four tests - the
cached-Exchange half of the short-decoded-id check, `T2/LiveExchangeHubArtifactTests` (no tagged item
in any folder the sweep covers), `T2/LiveExchangeStoreHashTests` (Q113 (b)) and, from the Q99
follow-up branch, `T2/LiveExchangeFolderPathTests`. Three pass. **The fourth found one item tagged
`[OutlookAI-McpTest]` in the mailbox's Sent Items** - a leftover from the workstation years, before
this VM existed; nothing this VM ran created it (its census before and after every run is identical).
It stayed until the maintainer decided how it goes (Q138): on 2026-11-18 a tested one-off moved it to
the bystander's Deleted Items, below - never a hand. The count tripwire reported 0 failures and 0 notes
on every run.

**Q113 (b), answered**: Outlook ties a cached Exchange store to its index root by the store hash of
the profile's `PR_MAPPING_SIGNATURE` - `outlook_health` reports `matchedBy` `storeHash`,
`matchedInput` `profileMappingSignature` for the mailbox, `storesNotInProfile` 0 - so the name
fallback is not what finds a cached Exchange store (`McpServer/README.md`, load-bearing fact 16).

**A VSTest property this filter depends on, measured 2026-10-03.** To the filter, a test that does
not carry a trait has the value `None` for it: `Requires=None` lists all 3,144 tests without a
`Requires`, and `Bogus=None` lists every test. So a clause `Key=None` selects every test that never
declared the key - the opposite of what it reads as - which is why the trait's value is `Nothing`,
and why `T1/LiveTierInventoryTests` refuses `None` as a trait value and in any derived filter. A key
or value spelt wrong otherwise selects nothing (`Category=Live&Bogus=Thing` lists none) - the safe
direction: an empty run. List first (`--list-tests`) and read the list.

---
## 5. What is in here

| Path | What it is |
| --- | --- |
| `testbed.json` | The parameter set. Corpus quad, expected plan output, build cost, guest layout, and an explicit list of what is still unrecorded. Its `vmName` is the guest this was **measured on**, not a guest to build (§3). `corpusIdConvention` also records the indexed guest's **minimum corpus size, 160,000 items** - a requirement, so the index tier's latency bounds are tests there - with, since 2026-10-03, the seed, anchor, size, plan and build cost of the 160,000-item Corpus A built on that guest that day, read off its manifest, and the 20,000-item corpus before it as `_previous`; and, under `populations`, the ids and seeds of the generated hub, bystander and identity populations and what each holds: all six built as generator v2 on 2026-10-03 - `OutlookAI-Unindexed`'s without undated items (runbook §4.1d), `OutlookAI-Indexed`'s with the hub's and the bystander's undated contacts (§4.2c). The `OutlookAI-Unindexed` three's earlier v1 build, with faults, survives only in that guest's `CP-11` checkpoint as evidence (runbook §4.1 step 6). (Corrected 2026-10-03; it said none was built as v2.) Its `liveTestSettings` section holds each guest's live-test settings values, keyed by VM name - **placeholders until they are read off the guest over COM**, which nobody has done yet - except the values that are recorded decisions, which `_decided` lists: the probe term and three of the subject-only probe's fields are the population generator's own constants. **Corrected 2026-09-27:** `OutlookAI-Unindexed`'s values were read over COM on 2026-09-24 and its section renders (runbook §4.1 step 8). **And `OutlookAI-Indexed`'s, 2026-10-03** (runbook §4.2c): read over COM in its tier profile and rendered, with `corpus` null - and the same morning with the 160,000-item corpus declared (§4.2d); its `_readOffTheGuest` note says both. `_decided` also records the mail sink - both guests declare their loopback sink (Q71). |
| `live-test-settings.example.json` | Complete example of the gitignored settings file, every field present, placeholders only - the watched and the indexed list, the probe term and the subject-only probe as a test guest carries them, and (2026-09-24) `hubPopulationManifestPath`, the manifest of the hub's generated population that `guest/Reset-HubPopulation.ps1` rebuilds from and the frontier test reads - a test guest's field only; the maintainer's own file leaves it out. Every address in it is under `.invalid`, and `Tools/Checks/check-testbed-references.ps1` check 8 fails the build if one ever is not. |
| `live-test-settings.template.json` | The same shape as the example, holding **tokens only**: every value is a double-brace token spelling its own JSON path in a guest's `liveTestSettings` section. `Tools/Checks/check-testbed-references.ps1` check 8 fails the build if its fields stop matching the example's or a value in it stops being a token, and `T1/LiveTestSettingsTemplateTests` renders it with synthetic values through the live tier's own loader. |
| `live-test-settings.synthetic.json` | A synthetic four-store indexed guest's values, in the shape of a guest's `liveTestSettings` section of `testbed.json`: `.invalid` addresses and made-up store names only. `T1/LiveTestSettingsTemplateTests` and `host/New-LiveTestSettings.ps1`'s `-SelfTest` both render the template with it, one copy for both (2026-11-20, the code-sharing survey's T16), and `Tools/Checks/check-testbed-references.ps1` check 8 fails the build if its fields stop matching the template's or an address in it stops ending in `.invalid`. |
| `host/New-LiveTestSettings.ps1` | Renders one guest's gitignored `live-test-settings.json` from that template and the guest's section of `testbed.json`, into `.work/`. `-VMName` is mandatory (§4a). **Refuses** while any value is still a placeholder (naming each), anything the tier would refuse at start, and the documented rules the tier does not itself enforce - a bystander must also be in `expectedStoreDisplayNames`, the corpus store must be a bystander, the hub must be shaped as an address; on the indexed guest the indexed list must run hub, bystander, corpus, with every entry but the corpus named as an address, and carry the generator's probe term and a complete subject-only probe on the hub; on the unindexed guest the indexed list, the probe term and the probe block must be empty or absent; every address must be under `.invalid`; a corpus below the size `corpusIdConvention` requires is refused; and (2026-09-24) every guest must name its hub population's manifest, `hubPopulationManifestPath`, as an absolute `corpus-<id>.jsonl` for the ONE hub id `corpusIdConvention.populations` assigns that guest - never the measurement corpus's manifest. **Never writes into a `live-fixtures` directory on the host**, however the path is spelled - checked first, on the resolved path and again on the path Windows reports - and inside a git working tree only under `.work/`. Prints the `Copy-ToGuest.ps1` line for the guest's destination, and what it could not check: that the guest's tier profile actually mounts every store it names. **Has rendered a real guest's file: `OutlookAI-Unindexed`'s**, first on 2026-09-24 from that guest's section, filled with the store names read over COM in its tier profile - rendered and admitted, the same SHA-256 on host and guest (runbook §4.1 step 8, `CP-13-LIVE-SETTINGS`) - and again for §4.1a on 2026-09-27, and for §4.1d on 2026-10-03 (`CP-12B-POPULATIONS-V2`). **And `OutlookAI-Indexed`'s, 2026-10-03** (§4.2c, `CP-16C-POPULATIONS-V2`), read in its tier profile the same morning - with no corpus block: the tier profile did not mount Corpus A then - **and again that morning with its 160,000-item corpus declared** (§4.2d, `CP-17C-CORPUS-160K`): the first corpus block the renderer has admitted for a real guest, at the minimum it holds that guest to. (Corrected 2026-09-27; it said "Never rendered a real guest's file", written five hours before the first one.) `-SelfTest` is 179 assertions over its decisions, 0 failures, under Windows PowerShell 5.1 and PowerShell 7 (2026-09-24). `-SharedMailboxName` renders the Exchange VM's second Outlook profile instead: the real mailbox's account alone, read-only, and the named mailbox its one delegate (2026-12-28, runbook §4.21). |
| `guest/autounattend.template.xml` | The unattended-install answer file. Locale, disk layout, local account, autologon - and placeholder tokens where the password goes. Contains no credential and must never contain one. |
| `host/New-AnswerFile.ps1` | Fills that template from the gitignored credential and packages it as a small ISO. **Refuses a volume whose first-logon script does not set the account's password never to expire** (2026-11-17, read from the script's syntax tree), and `-SelfTest` pins that and its other checks on the committed template and script. Writes into gitignored scratch only, and refuses anywhere else. `-VMName` is mandatory (§4a). The ISO holds the guest password in clear text; step 3a deletes it once setup has consumed it. **Refuses to replace an ISO already at its output path** unless `-Replace` (2026-09-24): on this route one survives only an unfinished build or a guest whose checkpoints reference it - both current guests' do (§1b) - and replacing deletes the old file first. That refusal was run on the workstation against a stand-in file: it refused before reading the credential or writing anything. |
| `guest/Complete-FirstLogon.ps1` | The first-logon fix-ups the answer file cannot express: the en-NL language list, the home location, the locales, the account's password never expiring (2026-11-17; section 4), no sleep, no fast startup. Logs and reads back everything it set. **Guarded since 2026-09-24** by a restated two-axis guard - `vmadmin` AND a computer name starting `OAI-`, the answer file's own convention - because the answer volume carries it alone; it refuses before opening its log, so a refusal leaves a guest with no `first-logon.log` at all. Refusal proven on the workstation (no arguments and `-SkipPower`: nothing written, every setting it names unchanged); its guard's inputs were measured at a real first logon on 2026-09-15 (`on OAI-UNINDEXED as vmadmin`), but the guarded script has not yet run at one. |
| `host/New-TestbedVm.ps1` | Creates the Hyper-V guest, attaches the Windows ISO and the answer volume, boots it, and records the spec it chose. `-Name` is mandatory (§4a). **`-CompleteInstall`** (step 3a, 2026-09-24) finishes it: waits for the first-logon log's DONE line, ejects both discs, takes `CP-01-WIN-CLEAN` with no disc in it, and deletes the answer ISO once no VM or checkpoint on the host references it; it refuses on a guest whose `CP-01-WIN-CLEAN` already holds a disc - both current guests - changing nothing. **First run 2026-10-03, building `OutlookAI-Build` (§1c), and it refused twice, safely, before it finished:** the first-logon wait read the log's DONE line, but the eject read-back went through a VM object fetched before the eject and still listed both ISOs, and the checkpoint read-back straight after `Checkpoint-VM` listed none. Both now read by name and poll (30 s, 60 s); re-run, it went straight to the answer ISO and deleted it. `-StaticMemory` since the same day: `New-VM` here leaves dynamic memory on with a 1 TB ceiling, and the spec file now records the memory the VM actually got. `-SelfTest` covers its decisions, 28 assertions in both shells. |
| `host/Publish-GuestPayload.ps1` | Publishes the MCP server and the remediation tools on the host and zips them for copy-in. Host-only, so it takes no VM name; one payload serves both Outlook guests. `-Only` takes one of the two, and `-Framework` another target framework, for a released version (`host/Invoke-LiveTierOnGuest.ps1 -ReleasedServer`, 2026-12-21). |
| `host/Get-GuestCredential.ps1` | Loads the guest credential from the gitignored fixtures directory. Documents the one place a credential may live; contains none. `-VMName` is mandatory (§4a). |
| `host/OwnEditionModules.ps1` | **Not run on its own: dot-sourced** near the top of every host script that uses a Security or Utility cmdlet - `Get-GuestCredential.ps1` (and so every script that fetches a credential through it), `Copy-FromGuest.ps1`, `Get-MailSinkMedia.ps1`, `New-LiveTestSettings.ps1`, `Publish-AddInPayload.ps1`, `Publish-LiveTierPayload.ps1`. Imports the running PowerShell's OWN copies of those two modules by path. Windows PowerShell 5.1 started by `Start-Process` from PowerShell 7 inherits 7's module path and cannot use 7's copies - no `ConvertTo-SecureString`, no `Get-FileHash`, no `Cert:` drive - measured 2026-09-27; everywhere else the import changes nothing. |
| `host/Copy-ToGuest.ps1` | Copies a file or a zip into the guest over PowerShell Direct. `-VMName` is mandatory (§4a). |
| `host/Copy-FromGuest.ps1` | Gets results, logs and the corpus manifest back out. `-VMName` is mandatory (§4a), and it also names the subdirectory results land in. **The manifest goes to the shared root** - safe because each guest has its own corpus id, and kept there so a reused id still collides visibly; **`measure.jsonl` and the logs go to `<Destination>\<VMName>\`**, because what differs about a transcript is the machine that produced it (§3). It refuses to replace any pulled file whose content differs, unless `-Force` says you mean it. |
| `guest/Register-InteractiveTask.ps1` | The session-1 scheduled-task recipe. Everything COM-touching goes through it. **Guarded since 2026-09-24** (`Assert-TestbedGuest`, so `guest/OutlookMapiInterop.ps1` must sit beside it - §1 step 4a - and since 2026-11-20 `guest/ScriptHelpers.ps1` too, for the token read): on the workstation it refused before creating a job directory or touching a task; for `vmadmin` on a guest the guard returns silently - **run on `OAI-UNINDEXED` 2026-09-24, three jobs.** **`-RunLevel Highest|Limited` since the same day**: Highest, ELEVATED, stays the default - every caller before it expects it, and the installers refuse without it; Limited, NOT elevated, is what the live tier runs at (§4c says why: an elevated Outlook never feeds the index, and COM does not attach across integrity levels). A Limited job whose token is elevated anyway refuses before any of its work runs (exit 4), and an `OUTLOOK.EXE` already running at the other level is named in a warning. Measured there: the default gave the job `High Mandatory Level`, Limited gave `Medium`, and a Limited job's own script re-run from an elevated shell refused with exit 4. **An inline `-Script` runs as its own `work.ps1` since 2026-09-27 (Q91)**, so its `exit N` reaches `exit.txt` - pasted into the wrapper, as before, it recorded 0 - and a body that does not parse fails at once with exit 1 instead of leaving no `exit.txt`; `-ScriptPath` is unchanged, byte for byte. Proven on the host under both PowerShells; the guest check still owed is `Docs/live-tier-on-the-vm.md` section 8 item 10. **Its wait for `exit.txt` runs on a stopwatch since 2026-11-18**: on a frozen guest a wall-clock deadline twice ended it while the work still ran (`Docs/live-tier-on-the-vm.md` section 4.5). |
| `host/Set-GuestClockFrozen.ps1` | **The frozen clock of the two Outlook guests (Q130 (a), decided 2026-10-03).** `-Verify` (the default, read-only) is the guard a live run calls after its restore and staging, right before the suite: time sync OFF, the guest restored from the frozen checkpoint `testbed.json`'s `frozenClocks` records, and its clock - read over PowerShell Direct - no more than 2 minutes before the frozen instant and no more than the record's `suiteStartWithinMinutes` after it; exit 0 `FROZEN`, 1 `NOT-FROZEN` or `CLOCK-MOVED`, 3 cannot tell, 4 refused. `-FromCheckpoint <running checkpoint> -NewCheckpoint <name> -Execute` makes a frozen checkpoint: saves the VM, restores the base (Saved), turns time sync off while it is saved, starts it - it resumes at the base's own instant - checks the clock holds its offset for 20 s, takes the checkpoint between two clock readings, proves it by a restore, and leaves the VM saved on it; it never deletes or overwrites a checkpoint and never restarts the guest. Refuses the build VM (its runner needs the host's clock) and `OutlookAI-Exchange` (Microsoft 365 needs real time) by name. Runbook §4.5 is the record |
| `host/Restart-Guest.ps1` | **The way to restart a guest - the only one.** The restarts on record before 2026-09-24 were mostly `shutdown /r /t 5` (or 10, 15, 20), and Microsoft documents that a timeout above 0 implies `/f`: each of those FORCE-CLOSED whatever Outlook was still running, PSTs open. This one quits Outlook first, the way mailbox-safety rule 7 says, in session 1 at Outlook's OWN integrity level (it reads the process token - an elevated caller cannot see a non-elevated Outlook in the Running Object Table, nor the reverse): attaches to the RUNNING instance - through the Running Object Table first, and after 20 s through the running instance's class object, the way the product's own server attaches, because Office joins the Running Object Table only once its window loses focus and on an unattended guest nothing takes it (KB 238610, and measured: a minute of `MK_E_UNAVAILABLE` from an Outlook nine minutes up); refuses on any visible Outlook dialog, an open Inspector, a non-empty Outbox in any store, the installer mutex or a known COM client (`OutlookAI.McpServer`, `OutlookAI.RemediationTools`, `testhost`); releases every COM reference before `Quit()`; and waits for OUTLOOK.EXE to leave, never killing it. Then `shutdown.exe /r /t 0` with no `/f`, and it waits for the heartbeat to drop and return, a LATER boot time (proof a restart happened) and the console session Active. `-CancelLogonPrompt` presses Cancel on the tier profile's POP3 "Internet Email - tier" logon prompt, which that profile raises at every start; nothing else is ever clicked, and a security prompt is always a refusal. Dry run without `-Execute`. **RUN 2026-09-24 on `OutlookAI-Indexed` 18 times - 3 with an elevated Outlook up, 15 with a non-elevated one: 16 restarts, Outlook gone by the first check after `Quit()` every time and the console Active again 19 to 47 s after the request (the slower half spent 20 s on the Running Object Table before attaching through the class object); and 2 refusals that forced nothing - one behind a second POP3 logon prompt, one when it could not attach - the two cases the multi-prompt cancel and the class-object attach were then added for.** One of the 16, before its wait loop was fixed, restarted the guest and then sat waiting for a heartbeat drop it had missed; it now watches the boot time as well. `-SelfTest` (34 checks, pure) pins the session parser, the refusal codes and - by parsing this file - that it issues no forced shutdown, `Stop-VM`, `Restart-VM` or kill. **Since Q130 (a), 2026-10-03, it REFUSES A FROZEN GUEST** - one whose Hyper-V time synchronisation is off - in its preflight, exit 2, before anything changes: a restart brings that guest back at the real date, and a live run never restarts one. `-Refreeze`, for work outside a run only, restarts it and then sets its clock to where its own time had run to - measured on `OutlookAI-Unindexed`, the boot itself came back 7.07 days away from the guest's own time and the correction left it 0.0-0.2 s off (runbook §4.5). |
| `guest/OutlookMapiInterop.ps1` | **The name is historical: there is no MAPI in it any more.** It held ~550 lines of C# Extended MAPI interop - `IProfAdmin`, `IMsgServiceAdmin`, the table readers - whose central call was RUN 2026-09-16 AND FAILED (`MAPIAdminProfiles` returned S_OK; the QueryInterface for `IID_IProfAdmin` returned `E_NOINTERFACE`, Office LTSC 2024 16.0.17932.20884). It is **deleted** rather than kept as a fallback, because an unexercised second route is the bug this file was just bitten by - and every script dot-sourcing it was paying an `Add-Type` compile for code nothing could call. It is one `git show 8b610c2` away. What remains is the shared guest layer: the `vmadmin` guard, the PST path normaliser, and one Outlook COM session helper whose release path is shared rather than copied. **Its REOPEN section records the ten-line experiment, RUN 2026-09-24 on `OutlookAI-Indexed`: the hypothesis is REFUTED.** The interop had declared `IProfAdmin` as `{00020379-...}`; Microsoft's `MAPIGuid.h` has `IID_IProfAdmin` = `{0002031C-...}`, and on this build `QueryInterface` for `00020379` returns `0x80004002` while `0002031C` returns `S_OK` with the same pointer. The `E_NOINTERFACE` was the declaration, not Office - `IMsgServiceAdmin` and `IMsgServiceAdmin2` were declared with wrong IIDs too. Nothing was rebuilt on it (knowledge only, by decision). **Dot-sourced, never run directly.** |
| `guest/New-OutlookProfile.ps1` | Creates an Outlook profile with no GUI by writing a `.prf` and pointing `ImportPRF` at it, each PST under an exact display name; also `-Preflight` (read-only), `-Verify` (`-WithOutlook` adds the COM read), `-ClearImportPrf` and `-SelfTest`. **RUN 2026-09-24 on `OAI-UNINDEXED`, from CP-05. The import WORKS** - `ImportPRF` consumed within 5 s, the profile created and made default, every named PST created (two in one `.prf`: the repeated service block is confirmed) - **and the account-less profile it makes does NOT open unattended**: Outlook stops on "Email Account Setup" at every start (First-Run absent, and put back) and COM reads "You are not connected". So `-Execute` now **refuses unless `-AcceptAccountWizard`** and names the unattended route, measured end to end the same day: `OUTLOOK.EXE /PIM <name>`, then `guest/Add-OutlookPstStore.ps1` per store - which `-Verify -WithOutlook` then passes. The run also found `-Verify` dead on its first line (a script-scope `foreach ($store ...)` was the `[string[]]` `-Store` parameter; `-SelfTest` now reads its own syntax tree for that), a stray-PST scan blind to `ForcePSTPath`, and a mail-account count that counted the profile's data files. `-Verify` removes a lingering `ImportPRF` once the import has run (§4b-i). `-SelfTest`: 154 assertions, 0 failures. |
| `guest/Add-OutlookPstStore.ps1` | Adds a PST to the profile Outlook is running, with an **exact** display name: `NameSpace.AddStoreEx` and then a rename of the store's root folder. Needs Outlook **running**, works on the profile Outlook has open and refuses if that is not the one named, matches stores on `FilePath`. `-NameProbe` is **gone** (§6 item 10 answered it). **RUN 2026-09-24 from CP-05, every path, unchanged: it works** - `AddStoreEx` returned at once (no spin), `Store.DisplayName` followed the rename, `@` included; a re-run is a no-op, a new name renames without a second attach, a taken name and the wrong profile are refused before anything runs; and into a fresh `/PIM` profile it made the corpus-profile shape `guest/New-OutlookProfile.ps1` now points at. `-SelfTest`: 39 assertions, 0 failures. |
| `guest/Set-DefaultOutlookProfile.ps1` | Switches the default profile and switches the profile prompt off, through the HKCU `DefaultProfile` and `PickLogonProfile` values (the `IProfAdmin` route failed on a wrong IID declaration, not on Office - see the interop row). Closes §6 item 5. **RUN 2026-09-24 from CP-05 and it works end to end**: a profile that does not exist is refused with the key's own last-write time unchanged, a running Outlook is refused, both values read back, and after a restart Outlook opened the named profile with no prompt - confirmed over COM. One output fix: an `Office\8.0\Outlook` key holding only `First-Run` was offered as "`-OfficeVersion 8.0`". `-SelfTest`: 64 assertions. Matters more than it looks: the corpus tool LOGS ON with the default profile and does not attach to whatever Outlook is running, so the wrong default makes a corpus build refuse. `-CreateEmpty` makes the named profile first, empty, and refuses one that is there: Outlook's next start then opens its own account setup (2026-12-28, runbook §4.21). |
| `guest/Dump-UiaTree.ps1` | **Read-only.** Dumps the UIAutomation tree of an open dialog and prints a VERDICT: whether Outlook's account wizard is a classic Win32 property sheet (addressable by locale-invariant numeric `AutomationId`) or Office's own DirectUI chrome (no stable ids - dead for a PowerShell client). Two minutes, and it decides the whole GUI-automation route. **Never executed.** |
| `guest/Rename-OutlookStore.ps1` | Renames a store to an exact display name, which the tier profile needs because Outlook names the store it mints 'Outlook Data File' and section 2.6 requires the hub store to be named as an SMTP address. **MEASURED WORKING 2026-09-15** - and it settles a question no documentation could: `Store.DisplayName` is read-only, but it DOES follow a rename of the store's root folder, `@` and all, without breaking the account's delivery-store binding. **Guarded since 2026-09-24** - its banner claimed an identity check it did not have, so on the workstation it would have renamed a real store; it now calls the `vmadmin` guard first and needs `guest/OutlookMapiInterop.ps1` staged beside it. Refused on the workstation with no COM object requested; renamed the minted store as vmadmin in both §1 rehearsals, and is a no-op when run twice. |
| `guest/tier-profile-forcepst.prf` | **The one that works, and `New-TierProfile.ps1`'s default since 2026-09-24.** A PRF with no PST service and no `DefaultStore`: Outlook mints the POP3 account's delivery store itself under `ForcePSTPath` - which `New-TierProfile.ps1 -Execute` now writes - and a store Outlook mints is a store Outlook binds, the step a text file cannot perform. Imported on both guests 2026-09-15/16, and from `CP-02` twice on 2026-09-24 by the scripts alone: `DeliveryStore` and its Drafts folder resolve (§1 says which order binds at the first start). Its banner used to say it had never been imported. |
| `guest/Set-OfficeFirstRunSuppressed.ps1` | Suppresses Office's own first-run dialogs and pins CLASSIC Outlook. `ImportPRF` silences the profile wizard and nothing else - a guest with a perfect profile still came up on "Your privacy matters", and a dialog on an unattended guest is a hang, not a prompt. **Run 2026-09-24 from `CP-02`, twice: all 13 values written and read back; at Outlook's first start after it (every visible window enumerated, in one of the two runs) the only dialog was the POP3 password prompt.** It does not cover the one-time "Check out our new look" dialog at the **second** start (§1). Guarded since 2026-09-24 (it had written Office policy values on any machine). It had also run before, from hand-run scratch that then deleted the three values it writes inside the Outlook key - `CP-05` lacks exactly those (`guest/New-TierProfile.ps1` banner). **Repaired on `OAI-UNINDEXED` 2026-09-24**: `-Verify` showed exactly those three missing, `-Execute` put them back, and they read 13 of 13 again after two Outlook starts and exits (`CP-06-FIRSTRUN-REPAIRED`). |
| `guest/Set-OutlookProgrammaticAccess.ps1` | **Q80: auto-approves Outlook's programmatic-access prompts on an offline test guest.** Writes the documented per-user Outlook security Group Policy under `HKCU\Software\Policies\Microsoft\Office\16.0\Outlook\Security` - `AdminSecurityMode` 3 ("use the security policy from the GPO settings") and eight `PromptOOM*` values at 2 ("Automatically approve"), every object-model category Microsoft documents (KB 926512; the Intune Office baseline reference says Outlook Security Mode must be set for any of them to apply) - rather than the machine-wide Trust Center value `ObjectModelGuard` (KB 3189806), which switches the guard off altogether and whose HKLM home is virtualised under Click-to-Run; the banner has the sources and the reasons. `-Execute` refuses while Outlook runs; `-Verify` is not a read-back: in session 1 it reads `Account.SmtpAddress` over COM from a child job inside a time limit, watches the session for a guard prompt, answers any prompt Deny so it never leaves a hang, and fails on it. Guarded on two axes (`vmadmin` and an `OAI-` computer name). **RUN 2026-09-24 on `OAI-UNINDEXED`**: a control with the values absent `PROMPTED` 0.7 s after the read; with them, `NO-PROMPT` (16 ms); every mode refused on the maintainer's workstation with its policy key unchanged. `-SelfTest`: 43 checks under 5.1 and 7. |
| `guest/New-PopAccountPrf.ps1` | A **spike**, not a route: the one free candidate for creating a POP3 account, plus the read-back that says how far it got. Expected to fail; §4b says why. **Never executed.** |
| `guest/Set-AccountSignature.ps1` | Gives the identity account its signature, by driving the shipped `manage_signature` tool rather than improvising. Runs **after** the accounts exist. **Run twice**: with the old server on `OAI-UNINDEXED` it bound the data-file entry and still printed `Verified`; with the fixed server on `OAI-INDEXED`, the account's own entry. Run it at Outlook's integrity level (its banner). Its stdio client is `guest/McpStdioClient.ps1` since 2026-11-18, which also stops it at a refusal of the tool's own, where it used to read only a JSON-RPC error. A run on a signature that already exists is an update, and an update sends every rendition the signature has (Q205 (d)): give `-BodyHtml` and `-BodyRtf` beside `-BodyText`, or the tool refuses it and writes nothing. |
| `guest/McpStdioClient.ps1` | **The one stdio client of the shipped MCP server (2026-11-18, Q154).** Dot-sourced, runs nothing: start the server, send a request and match its reply by id, call a tool - a JSON-RPC error or the tool's own refusal throws with what the server said - and stop it, reading its standard error all along so a full pipe never stops it. It can also start the server without the initialize, send a request now and read its reply later, give back nothing for a silence instead of throwing, keep a read that outlives a reply's time for the next one, end several sessions at once and kill a server that will not end. The shape `guest/Invoke-GuestMeasure.ps1` proved; `guest/Set-AccountSignature.ps1`, `guest/Set-SignatureSettings.ps1`, `guest/Invoke-GuestMeasure.ps1` and `guest/Measure-PinWindows.ps1` use it - the last two had clients of their own until 2026-11-18 - and `guest/Set-SignatureSettings.ps1 -SelfTest` holds it: its pure parts, and a stand-in server it talks to. |
| `guest/Serve-SearchServiceRequests.ps1` | **What a live test may not do to Windows Search itself, done for it on request (2026-12-26, question 260).** `-Start` registers a task of the guest's SYSTEM account that answers request files: stop, start or end the service, throw the index away, trace its queries, freeze the processes that read mails for it or end them at their work, fill the disk. Started by the runner's `-SearchServiceRequests`; refuses any computer but an Outlook test guest. |
| `guest/Set-SignatureSettings.ps1` | **A signature setting an administrator makes, before Outlook starts (2026-11-18, Q200 (a) and Q201).** `-Scenario GroupPolicy`: Group Policy's `NewSignature` and `ReplySignature` under `HKCU\Software\Policies\Microsoft\Office\16.0\Common\MailSettings`; `-Scenario Preference`: the same two in Outlook's own `Common\MailSettings`; `-Scenario PreferenceNoOwnNew`: the deployed setting again, with the hub's own default for replies instead of new mail; `-Scenario NoSetting`: the control - the hub's own defaults for both, their test signatures, and no registry value. Each setting names test signatures, and the hub account gets one default of its own beside them - for replies under the policy and under PreferenceNoOwnNew, for new mail under Preference - so each run ranks the setting against the account's own for one scope and shows the setting alone for the other. The values are REG_EXPAND_SZ unless `-ValueKind String`. The signatures and defaults go through the shipped `manage_signature` over stdio (`guest/McpStdioClient.ps1`), before the registry values, which it refuses afterwards. `-Execute` refuses unless elevated, on a test guest that is not the Exchange VM, with Outlook closed and nothing of its plan already there; then makes it and says `SET` or `NOT-SET`. `-Verify` reads it back; `-SelfTest` is pure. `host/Invoke-LiveTierOnGuest.ps1 -SignatureSettings` runs it between the frozen-clock guard and Outlook's start; the checkpoint restored at the end of the run undoes it. Runbook section 4.14. It refuses the Exchange VM but for `NoSetting` in that VM's second profile, `OutlookAI-Shared`, and there only while the policies that keep signatures out of the mailbox stand (2026-12-28, runbook §4.21). |
| `guest/Install-MailSink.ps1` | Installs **Inbucket 3.1.1** as the loopback sink the POP3 accounts point at, from a **staged** package - never a download - pinned by a mandatory, undefaulted SHA-256. A SYSTEM scheduled task starts it at boot through a generated launcher, because Inbucket takes its configuration from the environment only and is not a Windows service. `-Verify` **proves the round trip over raw sockets** rather than reporting open ports: an empty POP3 password accepted, a submitted message returned byte-intact through every dot-stuffing case and a base64 attachment, `TOP` working, one mailbox blind to another's mail, numbers fixed after `DELE`, deletes only at `QUIT`, nothing resurrected and no id reused after a restart. It writes to and deletes from two probe mailboxes of its own only - no account reads them - and opens the accounts' mailboxes read-only. Touches no Outlook, no MAPI and no mail item. **RUN 2026-09-24 on `OAI-UNINDEXED`: `SINK-READY` at the first `-Execute`**, every check passing, and again after a graceful restart with the sink started 7 s after boot; `-SelfTest` 104 assertions on the guest's 5.1. Its own log is written through a 4 KB buffer, so read it after more has been logged (its banner). `-Uninstall` not yet run on a guest. Replaces the smtp4dev version, which never ran. |
| `guest/Set-OutlookIndexingDisabled.ps1` | Sets a guest's Outlook index state in BOTH directions, then proves it by asking the SERVICE and the CATALOG - never by reading back what it wrote. `-Execute` takes Outlook OUT: a user EXCLUDE rule for `mapi16://{SID}/`, then a wait for the indexer to purge any Outlook row crawled before it (`-PurgeMinutes`), and only then the documented policy `PreventIndexingOutlook = 1` and a service restart - an order that is a measured finding, not a style (below). `-Enable -Execute` puts it IN: policy 0, plus the search root and a user INCLUDE rule. Both go through the Crawl Scope Manager API in `guest/SearchCrawlScope.cs`, **which must be staged beside it**, and both are read back with `IncludedInCrawlScopeEx` and refused if the service disagrees. It never disables the Windows Search service (a machine with no indexer is the product's "index unreachable" branch, not a store with no frontier) and never writes a crawl-scope registry key (an administrator cannot - measured on Q68, which made that layer read-only). `-Verify` reports the service's own verdict and reason for the scope, every mapi rule and root it holds, the catalog's status and items-to-index counters, and - twice, `-SettleMinutes` apart - the Outlook rows PER STORE. Five verdicts; `INDEXED` now means the crawl has FINISHED (the same count on both readings, nothing queued, at least `-MinimumOutlookRows`). **RUN 2026-09-24 on `OutlookAI-Indexed`, both directions (Q69):** from a clean checkpoint `-Enable -Execute` put the scope in (`included=True reason=USER`), and with Outlook started non-elevated `-Verify -WaitMinutes 30 -MinimumOutlookRows 20000` said `INDEXED` once the crawl had finished (7.6 to 9.6 minutes, four runs; 20,048 rows over three stores). From that indexed checkpoint `-Execute` wrote the rule, watched the indexer purge all 20,048 rows itself in 4.5 minutes, then wrote the policy and restarted the service: `UNINDEXED`, reason `USER` - and still `UNINDEXED` after a non-elevated Outlook had run 5 minutes on top of it and the guest had been restarted. The order it used before - policy, rule and restart in one go - purged nothing (all 20,048 rows still there after a reboot), and neither did the rule followed by a restart; `-RebuildCatalog` then removed them at once. The policy on its own is not a crawl-scope rule at all: the service still reports the scope IN. `-Verify` now re-reads the service with every reading, after one taken seconds after a restart judged a live catalog `NO-INDEXER` on a stale "Stopped". **And its row count runs under a timeout of its own since 2026-10-03** (`$CountCommandTimeoutSeconds`, 900 s): with the 160,000-item corpus in, ADO's default 30 s ended both readings with `QUERY_E_TIMEDOUT` (`0x80041607`) at 180,989 catalog items, and a probe that fails is `NO-INDEXER` - on an idle, complete index. With it, `INDEXED`, 180,518 rows, about 70 s a reading (runbook §4.2d). The TOP 1 probes keep the default. History: the 2026-09-16 `UNINDEXED` on `OutlookAI-Unindexed` proved only that that guest held no Outlook row - it had never had Outlook in scope either. `-SelfTest` (24 checks, pure) drives the verdict table, pins that the file writes no crawl-scope registry key, that the exclusion runs rule > purge wait > policy > restart and that every reading re-reads the scope and the service, and compiles the interop and checks every IID and vtable slot. |
| `guest/Start-OutlookUnelevated.ps1` | Starts Outlook on a named profile in the interactive session **WITHOUT elevation** - a one-shot interactive task at `RunLevel Limited`, the token a user double-clicking Outlook gets - and returns once its main window is up, having read the new OUTLOOK.EXE's token and FAILED if it came up elevated anyway. Exists because an elevated Outlook never feeds the Windows Search index (measured, `Docs/live-tier-on-the-vm.md` section 8 item 22) and `guest/Register-InteractiveTask.ps1` - the only other route into session 1 - was `RunLevel Highest` only (Limited since 2026-09-24, and still Highest by default). Refuses while Outlook is already running and refuses a profile that does not exist (the profile picker would be a hang). Starts Outlook and nothing else - no COM, no mail item, never quits it; `host/Restart-Guest.ps1` does that. Section 1 step 8c. **RUN 2026-09-24 on `OutlookAI-Indexed` 9 times: the Explorer window up 3 to 7 s after the start, and the token NOT elevated every time; once it refused, correctly, because an Outlook was already running.** **It waits 20 minutes for the window since 2026-11-18** - 10 before, which the indexed guests' Outlook overran in eight runs while the host's processors were saturated - and when the time runs out it logs Outlook's processor time, the share of it in the last minute, and its visible windows, so a slow start can be told from a blocked one. Every wait in it runs on a stopwatch, never on the wall clock (`Docs/live-tier-on-the-vm.md` section 4.5). `-SelfTest` (25 checks, pure). |
| `guest/Measure-PinWindows.ps1` | **Q118's probe - RUN 2026-10-03 on `OAI-UNINDEXED`, ten scenarios, the results in `McpServer/Docs/com-host.md` ("Pins left behind, measured").** Drives the staged server over stdio as an MCP client does - `initialize`, then `list_folders` and nothing else - against an Outlook started the way a user starts it (visible, NOT elevated) or started headless by a session; ends each session normally (stdin closed), several at once, or by killing its COM host only. Around every step a child process that releases everything and exits counts `Application.Explorers` with each one's window (`IOleWindow`, `IsWindowVisible`), what `ActiveExplorer()` returns, the Inspectors, every store's Outbox and every top-level OUTLOOK.EXE window. Then it ends Outlook by `Application.Quit()`, File > Exit or the window's close button (UI Automation), each only under mailbox-safety rule 7, and times whether OUTLOOK.EXE leaves; one that stays is ended by closing its hidden Explorers - never killed. Run it through `guest/Register-InteractiveTask.ps1 -RunLevel Limited`, staged beside it, `guest/OutlookMapiInterop.ps1`, `guest/McpStdioClient.ps1`, `guest/ScriptHelpers.ps1` and `McpServer/OutlookAI.Core/AddIn/NativeWindows.cs`; guarded (`vmadmin` and an `OAI-` computer name that is not the build VM's). `-SelfTest` compiles its helper types and pins the JSON-RPC framing, the rule-7 decision, the scenario table and that `Stop-Process` reaches only a COM host or its own child probe. |
| `guest/Measure-TrustRemoval.ps1` | **The leaked signing key's probe (Q193 follow-ups) - RUN 2026-11-17 on `OutlookAI-Unindexed2`, `Docs/live-tier-on-the-vm.md` section 4.8 the record.** Run through `host/Invoke-TrustRemovalProbe.ps1`, never by hand. `-Scenario RootStorePrompt`: a throwaway certificate made in memory, put into the user's Root store and taken out again with certutil started exactly as `Installer.iss` starts it (the 32-bit certutil, hidden, a console of its own); every prompt recorded - owner, title, text, when it was shown, its default button, its UI Automation tree - and answered (UI Automation when the button offers Invoke, the dialog's own WM_COMMAND when it does not); after every case whether Windows lists the certificate, trusts it as a root and names it in ProtectedRoots; and the route with no certutil, its registry key deleted and written back. `-Scenario InstallerCleanup`: the compiled installer and then its uninstaller, `/VERYSILENT`, each against VSTO trust entries planted for the leaked key in three spellings and for other keys - the leaked ones must go and nothing else, and each round must have installed or uninstalled. `-Execute` to act; the guard refuses anything but `vmadmin` on an `OAI-` guest that is not the build or Exchange VM. |
| `host/Invoke-TrustRemovalProbe.ps1` | **Runs that probe in one call (2026-11-17)**: refuses anything but an Outlook guest or its clone and a guest somebody else has leased, takes the lease, restores the guest's frozen checkpoint, stages the probe beside `guest/Register-InteractiveTask.ps1` and the two files it dot-sources, `guest/OutlookMapiInterop.ps1` and `guest/ScriptHelpers.ps1` (and for `InstallerCleanup` the compiled installer and its `Installer.iss`), runs it at `-RunLevel Limited` - `Highest` for `InstallerCleanup` on these guests, whose add-in was first installed from an elevated task: at `Limited` its uninstaller ended with exit 1 having done nothing, elevated it worked - fetches the results into `.work/trust-removal-runs/<run>/`, and restores the checkpoint, saves the guest and releases the lease on every path. `-Execute` to act. Exit 0 the probe passed, 1 it failed, 3 not run, 4 refused. |
| `host/Invoke-ReleaseRehearsal.ps1` | **The release candidate as people get it, in one call (2026-12-28)**: `-Candidate <the signed OutlookAI-v*.exe of a release dry run> -Execute`. The latest published release is installed on an unindexed Outlook guest, updates itself to the candidate, shows its Settings button, its switch per AI app and one request from its pane, with a picture of each, is uninstalled and installed again. Four more cases, each on the restored guest, `-Cases` for some of them: an uninstall ended half-way, the candidate on a PC that never had OutlookAI, and the update while Microsoft's .NET runtime cannot be had or stops half-way. `-Cases PaneOnly` looks at the pane alone. `-AiApps <folder>`, by default `.work\media\ai-apps`, holds copies of `claude.exe` and `codex.exe`, never logged in, for what the update leaves in their settings; without it the run goes without them and says so. `-ClaudeCodeOff` is the person who had told the released version not to register in Claude Code. It checks the candidate as an installed updater does (name, version, certificate, 50 MB), waits its turn as the runners do, stages, runs the guest half phase by phase and rests the guest on every path; `.work/release-rehearsals/<run>/summary.txt` says every check. Exit 0 pass, 1 a check failed, 3 not run, 4 refused. `Docs/live-tier-on-the-vm.md` section 4.19: the record, and what it leaves unproven. |
| `guest/Measure-ReleaseRehearsal.ps1` | The guest half of `host/Invoke-ReleaseRehearsal.ps1`, never run by hand. `-Phase Prepare` takes out the add-in the checkpoint holds and sets up a loopback server that answers for GitHub and for Microsoft's .NET download, under a certificate only that guest trusts; then the released version is installed, started, closed, updated by its own updater, started again, asked from the pane - by a stand-in for Claude Code, the live pane tests' own - looked at on screens at 125, 150 and 200 %, its error read from the screen by Windows' own text recognition, uninstalled and installed again; the other cases have phases of their own, which its header names. It works as a person does: Explorer's token, the windows' own buttons, a real pointer. It writes into one new mail's window through the pane, never saves and never sends. |
| `guest/SearchCrawlScope.cs` | **Not a script: C# source that the guest scripts compile with `Add-Type`.** The hand-declared COM interop for the Windows Search Crawl Scope Manager - `ISearchManager`, `ISearchCatalogManager`, `ISearchCrawlScopeManager`, `ISearchRoot`, `ISearchScopeRule` and their two enumerators, every method of each in `SearchAPI.h` (Windows SDK 10.0.26100.0) vtable order, each IID and each method carrying the header line it came from - plus the few helpers the scripts call: read the rules, roots and the service's own inclusion verdict, write one user rule (and its root) with `SaveAll`, read the catalog's counters, reset the catalog. These interfaces have no type library, so nothing can late-bind to them; a wrong IID fails loudly and a wrong slot silently calls a different method, which is why **two independent pins** exist: `T1/SearchCrawlScopeInteropTests` (the file is linked into the test project; start and end slot from the CLR, methods in metadata order, IIDs, against a transcribed header table) and `guest/Set-OutlookIndexingDisabled.ps1 -SelfTest` (Windows PowerShell 5.1's compiler, `Marshal.GetComSlotForMethodInfo` per method, its own IID table). Both were mutation-tested: a swapped pair, a wrong IID and a dropped method each fail both. C# 5 only; the loader strips its `#nullable` line, which that compiler rejects. **Guest-side on purpose, not in `OutlookAI.RemediationTools`**: that console also runs against the maintainer's real profile, and a writer of the machine's search scope has no business in it; `Add-Type` needs only the .NET Framework compiler every guest already has (no SDK, no .NET 10 runtime, nothing the Dependencies rule forbids), and the file is still pinned in CI because the test project links it. **Stage it beside `Set-OutlookIndexingDisabled.ps1`.** |
| `guest/Add-IdentityAccount.ps1` | Builds the **identity account** of `Docs/live-tier-on-the-vm.md` §2.8b - a second POP3 account in the tier profile with its **own** delivery store, `identity@vm.invalid`. Four phases, because they alternate between Outlook closed and running and the script never starts or stops Outlook: `-Phase Import` (renders `identity-account.prf`, `ImportPRF`), then `guest/Add-OutlookPstStore.ps1` attaches and names `identity.pst`, `-Phase CaptureStore` (reads that store's `StoreID` and Inbox `EntryID` over COM), `-Phase Bind` (writes those bytes into the account's `Delivery Store EntryID` / `Delivery Folder EntryID` - **the one undocumented step**), `-Phase Verify` (every account's delivery store and Drafts over COM, no two sharing). **RUN 2026-09-24 ON `OutlookAI-Indexed` END TO END, AND IT WORKS** - two accounts, two stores, each on its own, surviving a restart; checkpoint `CP-09-IDENTITY-ACCOUNT`. **RUN AGAIN on `OutlookAI-Unindexed` the same day, same result** (`CP-10-IDENTITY-ACCOUNT`), adding three measured facts now in its banner: the identity account prompts for its POP3 password until `New-TierProfile.ps1 -StoreSinkPassword -Execute` runs after Bind; closing Outlook needs a graceful quit, not a guest restart; and with Q80 applied `-TrySmtpAddress` reads both addresses with no prompt. A `.prf` alone cannot do it: measured the same day, Outlook binds an appended account to the profile's default store. **Both of those runs bound the account to the PST's hidden ROOT, not an Inbox** (runbook §4.1 step 6, defect 4: `identity.pst`, attached by `AddStoreEx`, has no Inbox, and `GetDefaultFolder(6)` handed back the root). **Since later that day - host-side, `-SelfTest` only, not yet run on a guest -** `-Phase CaptureStore` finds the Inbox only through the store's `PR_VALID_FOLDER_MASK` and REFUSES a delivery folder that is the root (or Top of Outlook data file, or a search root), nameless, or outside the visible tree; `-Phase Bind` refuses the same, and refuses a capture written before the check; `-Phase Verify` reads the account's `Delivery Folder EntryID` and fails on the root; and no phase creates Drafts any more (its designation is read instead). So on both guests as they stand CaptureStore refuses. **The fix, decided 2026-09-27 (Q87 (a)) and run on `OutlookAI-Unindexed` the same day: the identity store is MINTED** - `-Phase Mint` (Outlook closed: refuses a pending `ImportPRF`, an existing mint profile and a missing `ForcePSTPath`, and records the PSTs already there), `OUTLOOK.EXE /PIM IdentityMint`, `-Phase CaptureMint` (the one new default store of that profile: a designated, visible Inbox and not one item, and its path recorded), `guest/Rename-OutlookStore.ps1`, then the attach, CaptureStore, Bind and Verify above on that file, which the later phases take from the mint record. Measured by hand and then run as the phases, each from `CP-09B-EXCLUDED-RESTAGED`: CaptureStore PASSES from the tier profile and Verify says the account delivers into `Inbox` (node id `0x8082`) - checkpoint `CP-10B-IDENTITY-REAL-INBOX` (runbook §4.1b). **And on `OutlookAI-Indexed` the same day**, rebuilt from `CP-08B-RESTORED-BEFORE-IDENTITY` on the same route: CaptureStore passed from the tier profile and Verify says the account delivers into `Inbox` - `CP-09C-IDENTITY-REAL-INBOX` (runbook §4.2b). So "on both guests as they stand CaptureStore refuses" no longer holds: on both guests' current lines it passes (corrected 2026-09-27). `-SelfTest` (61 checks, pure, under 5.1 and 7). Needs `OutlookMapiInterop.ps1` beside it. |
| `guest/Reset-HubPopulation.ps1` | **The hub's per-run rebuild - decided 2026-09-24 (question D, option (a)): a script step every run procedure calls FIRST**, the ImportPRF pattern, not a paragraph somebody must remember. Guest only, session 1, through `guest/Register-InteractiveTask.ps1 -TimeoutSeconds 3600`. Everything it needs comes from the guest's own live-test settings: the hub (`testHubStoreDisplayName`), the manifest (`hubPopulationManifestPath`, whose file name is the population id) and whether to wait for the index (the hub in `indexedStoreDisplayNames`); the seed and the old anchor come off the manifest's header. With `-Execute`: refuses a Production profile, a running Outlook (it quits none it did not start) and a pending `ImportPRF`; makes the account-less profile the default, starts Outlook and waits 180 s, `corpus-teardown --execute` by the old anchor (two keys), moves the old manifest to `hub-history\<id>.<anchor>.jsonl`, `corpus-build --execute` against NOW and reads the new header back, quits the Outlook it started under mailbox-safety rule 7 (attached through the Running Object Table, every Outbox proven empty by its mask, no open window), switches back to the tier profile, starts Outlook NOT elevated through `guest/Start-OutlookUnelevated.ps1` (an elevated Outlook never feeds the index), and on the indexed guest runs `corpus-indexed` until the index holds the whole population. It ends by printing how long the frontier test can still catch a local-time misreading - 55 min after the newest item in a W. Europe winter - and this guest's opt-in value and filter for §4c's run. Stage it beside `guest/OutlookMapiInterop.ps1`, `guest/ScriptHelpers.ps1`, `guest/Set-DefaultOutlookProfile.ps1` and `guest/Start-OutlookUnelevated.ps1`. Every stop says how to resume; a quit that does not complete says restart the guest with `host/Restart-Guest.ps1 -Execute` and `-SkipRebuild`. **Run on `OAI-UNINDEXED` 2026-10-03, twice, and it worked end to end** (runbook §4.1d): `-SelfTest` 79/0 there under Windows PowerShell 5.1, the dry run, then `-Execute` - teardown to 0 remaining, 56 of 56 built, censused and read back, the quit in 2 s, Outlook back on the tier profile NOT elevated, the margin, opt-in and filter printed. **And on `OAI-INDEXED` 2026-10-03, at `-RunLevel Limited`, with the index wait** (runbook §4.2c): the hub's undated contacts kept by `--undated-contacts` on every verb (read off the manifest's shape key, Q98 (f)), both Outlooks started directly and NOT elevated, the index holding all 68 at its first ask. It refuses to `-Execute` elevated wherever the hub is indexed. No live run has read either guest's result yet, and each teardown leaves the hub's two emptied subfolders in its Deleted Items (runbook §3b item 7). `-SelfTest` 79 assertions under 5.1 and 7 on the host too, and the guest guard refuses it on the workstation. |
| `guest/Reset-OutlookOfflineStore.ps1` | **The Exchange VM's repair after a checkpoint restore (2026-10-08).** Sets every `.ost` in the autologon user's `%LOCALAPPDATA%\Microsoft\Outlook` aside - renamed `<name>.ost.stale-<UTC stamp>`, never deleted - so that the next Outlook start makes new ones and downloads both mailboxes afresh. A checkpoint restores the guest's disk and nothing on the Exchange server, so after a write run the restored `.ost` is older than the server and Outlook refuses it at its next start ("Outlook is using an old copy of your Outlook data file", measured on the second write run). Guest only, session 0 over PowerShell Direct, with Outlook CLOSED (`host/Restart-Guest.ps1 -Execute` first); it refuses a running Outlook and, through the guest guard, any machine but a testbed guest. `-Execute` renames; without it, a dry run. `host/Invoke-LiveTierOnGuest.ps1` calls it only when `-Checkpoint` names one: by default the Exchange VM's state is carried forward and its data files stay current. New data files are new stores to Windows Search, and the set-aside files' roots stay beside theirs: on 2026-11-17 the live tier's scope finder, which never guesses between two roots of one name (`T2/LiveIndexScopes.cs`), found none for the test account, and six index tests failed. So the runner calls it with `-ResetSearchIndex` - Windows Search rebuilds its catalog from nothing, in session 0 - and, once Outlook runs, `-WaitForIndexRoots` - in session 1, reading only, at most 20 minutes - until every store the staged settings index has exactly one root with something below it. `-SelfTest` for which files it renames and when a store is ready. `-TaggedRows <n>` with `-WaitForIndexRoots` also waits until that many live-tier mails are in the index (2026-12-28). |
| `guest/ScriptHelpers.ps1` | **The helpers the scripts share, in one copy (Q154, Q166 (b), decision 215 (a)).** Dot-sourced, runs nothing, takes no parameters: today `Invoke-NativeCommand`, through which every program call goes so that Windows PowerShell 5.1 cannot end a script on a program's first stderr line; `Format-Seconds`, the runners' durations; and `Invoke-Logged`, `Show-LogTail`, `Format-Argument` and `Test-IsElevated`, with which the build and release scripts run a program into log files under a deadline and ask whether they run elevated; `Split-CommaList`, a list parameter's values one each, since `pwsh -File` hands over `'a','b'` as one string; `Say`, a line of progress after the time, appended to the calling script's own `$LogPath` when it has one; `Write-ReportLine`, a line of a report the calling script keeps in `$ReportLines` and writes out at its end; and the runners' `Stop-Refused`, `New-RunId`, `New-RunDirectory`, `ConvertFrom-TrxText`, `Get-LeaseDecision` and `Get-TaskExit`: a refusal, a run directory's name, the directory itself, claimed so that two runs started in the same second never share one, what a TRX file says, whether a test VM's lease is free, the run's own or somebody else's, and the exit code of a task on a guest; and `Get-VmHeartbeatStatus`, what a VM's heartbeat reads in Hyper-V's own words, for the two host scripts that print it; and `Test-GuestIdentity` and `Assert-TestbedGuestIdentity`, the guest guard - whether a session is a test guest's by its account and its computer name, and the refusal a script throws anywhere else, in its own words; and the Outlook profile scripts' helpers - a real Outlook hive or the installer's shell, the note on the other hives, the hives and profiles on a machine, `New-OutlookHiveCandidate`, one of those hives, which the self-tests make their stand-ins for the registry with, the hive a script works in, the profile a .prf names, what `-Verify` does about ImportPRF and whether a profile entry is a mail account; and `Assert-Elevated`, `Assert-Bitness` and `Assert-OutlookNotRunning`, the guards that refuse an unelevated session, a 32-bit PowerShell and a running Outlook, each in its script's own words; and `Write-LogLine`, a line printed and appended to the calling script's own log with no time before it; and `ConvertTo-SelfTestText`, a value as a self-test compares it; and `Get-ShortHash`, the short SHA-256 prefix a measurement prints where a value may not be; and `Test-OutlookInThisSession` and `Connect-RunningOutlook`, the attach to the Outlook already running in the caller's own session - the Running Object Table first, the class factory only once an OUTLOOK.EXE is seen there, so it never starts one unless `-StartWithNoWindow` asks it to start one with no window, as `Measure-FolderIdResolution.ps1`'s cold read does - and which way it attached; and `Get-RunningOutlookAttachText`, those two as text, for the helper process that opens one of Outlook's modal dialogs - the Signatures dialog, Account Settings or Add Account - and is started with `-EncodedCommand`, so it has no file to dot-source them from, and for the job in which the add-in's installer asks a running Outlook whether the add-in is connected. And `Get-ProcessElevation`, whether another process's token is elevated, by its id - 1, 0, or -1 when it cannot be read - which a job or another machine's session is handed as text. And the add-in's VSTO trust and payload helpers that the guest's installer, `Tools/Switch-AddInBuild.ps1` and `host/Publish-AddInPayload.ps1` share: the URL a trust entry is keyed and compared by (`ConvertTo-InclusionUrl`, `Test-SameInclusionUrl`), a manifest's signing key and the comparison of two keys (`ConvertTo-RsaKeyValueXml`, `Get-ManifestSigningKeyXml`, `ConvertFrom-RsaKeyXml`, `Test-SameRsaKey`), the trust entries (`Get-InclusionEntries`), Outlook's hard-disable list (`Test-DisabledItemsMention`), and the payload manifest's shape (`Test-PayloadManifestShape`, with `Test-Sha256Text`, `Test-CommitText` and `Test-FourPartVersion`). A guest script that dot-sources it needs it beside itself, which step 4a stages. Here, in `guest/`, so that every route that carries the guest scripts to a machine carries it too; host scripts dot-source `..\guest\ScriptHelpers.ps1`, `Tools/` scripts `..\Testbed\guest\ScriptHelpers.ps1`. A dot-sourced `.ps1` and not a module, because under Windows PowerShell 5.1 a `.psm1` does not pass the caller's error settings through (measured 2026-11-18; the file's header says how). A script that must reach a machine on its own keeps a copy of what it needs there, marked `# travels-alone: <how>`, and `Tools/Checks/check-powershell-51.ps1` check 4 holds every copy to this file; what only its self-test needs it dot-sources inside `Invoke-SelfTest`, which runs in a whole checkout. |
| `guest/StagedLiveTestSettings.ps1` | **The one reader of the live-test settings a run stages on a guest (2026-11-17, Q189 (b)).** Dot-sourced, runs nothing: the staged file's path, `C:\OutlookAI-Q5\src\McpServer\OutlookAI.McpServer.Tests\live-fixtures\live-test-settings.json`, and `Get-SettingsValue` / `Get-StagedSettingsValue` / `Get-SettingsStrings`, so that a guest script names no real mailbox and reads the hub, a bystander or the indexed stores there instead. One copy for `guest/Reset-OutlookOfflineStore.ps1` and the three Exchange VM probes (AGENTS.md, Shared code); the live runner copies it in with every other file of `Testbed/guest`. `guest/Reset-OutlookOfflineStore.ps1 -SelfTest` holds its functions. |
| `guest/Measure-SignatureDialog.ps1` | **What Outlook's own Signatures dialog lets a user do under a signature setting, read-only (2026-11-18, Q156 (d)).** Run by `host/Invoke-LiveTierOnGuest.ps1 -SignatureSettings <scenario> -SignatureDialog` in the guest task, before the suite, with Outlook running: opens the dialog by Outlook's own command (`ExecuteMso('SignaturesStationeryDialog')` from a hidden helper), reads through UI Automation whether its New messages and Replies/forwards boxes are enabled and what they show, selects each test signature in its list to read whether Delete is enabled for it, and closes the dialog as Cancel does. The signature folder's files are hashed before and after. Writes a JSON reading the live test `LiveSignatureSettingsTests.SetBeforeOutlookStarted_TheSignaturesDialog_...` holds OutlookAI to. Its `-SelfTest` proves off its own and `guest/OutlookDialogUia.ps1`'s syntax trees that nothing but Cancel is pressed and nothing but the signature list is selected. |
| `guest/OutlookDialogUia.ps1` | **UI Automation over Outlook's own dialogs, one copy (2026-11-18, Q154).** Dot-sourced, runs nothing: opens the Signatures dialog by Outlook's own command from a helper process, finds windows and controls, walks a dialog's controls, closes a dialog only as Cancel does, and lists the signature folder. `guest/Measure-SignatureRoaming.ps1` and `guest/Measure-SignatureDialog.ps1` use it. |
| `guest/Measure-SignatureRoaming.ps1` | **Q147 R0-R2 on the Exchange VM, read-only (2026-11-17).** In session 1, Outlook running, the test account only: `-Step R0` the Office build, channel, product and licence state, every signature setting (per-account defaults in every profile, MailSettings, policies, the roaming switches, the folder name) and the signature files (name, size, SHA-256, a `<name> (<address>)` copy flagged); `-Step R1` opens Outlook's Options through `ExecuteMso('ApplicationOptionsDialog')` from a hidden helper, reads the Signatures dialog and the General page through UI Automation for an account selector, "Signatures on this device" and "Store my Outlook settings in the cloud" - since 2026-11-18 also whether that checkbox is on, its toggle state read and never changed - and closes each with **Cancel**; `-Step R2` reads, in the test account's store, whether `ApplicationDataRoot\49499048-0129-47f5-b95e-f9d315b861a6` is in the offline copy and its hidden items' message classes and which of a fixed set of property tags they carry - presence only. A name is printed only when test-prefixed or GUID-shaped; any other is hashed. Its `-SelfTest` also proves read-only off its own syntax tree. |
| `guest/Measure-OfflineWindow.ps1` | **Q145 on the Exchange VM (2026-11-17): the test account's "Download email for the past" in the VM's own Outlook profile - a local profile change, made only there, the checkpoint restored afterwards.** `-Step Export`/`-Diff` read every value of every section of the profile and name what changed, by property tag; `-Step Read` opens Account Settings, selects the TEST account's row (by its address, checked against "delivers to" and the dialog's own header before anything is touched), opens its Change dialog and reads the slider - positions 1 to 11, 7 = "1 year" - and closes it unchanged; `-Step Set -Position n` sets it through UI Automation and confirms with Next and the finish page's own button; `-Step WriteMonths`, with Outlook closed, writes property 0x6649 only in a section that holds it AND carries the test account's address. Never the other account's setting. |
| `guest/Measure-ExchangeIndexIds.ps1` | **Q132 on the Exchange VM, read-only (2026-11-17).** Does the route that turns a local data file's folder id into its index row - the row's `System.ProviderItemID`, which for a PST is the id's own node id (runbook, Q115) - work for the test account's cached Exchange store? For every top-level folder it reads the 46-byte id, `PR_RECORD_KEY` and `PR_SOURCE_KEY` over COM and the folder's own index row through Windows Search's OLE DB provider, and names which candidate - the id's tail, its global counter, the record key - yields the row's `System.ProviderItemID`: `WORKS` from the id alone, `THROUGH-OUTLOOK` from the record key only, or `DOES-NOT-WORK`. Other stores' index roots are counted, never read. |
| `guest/identity-account.prf` | The `.prf` template `Add-IdentityAccount.ps1` renders: `OverwriteProfile=Append` into the tier profile, one POP3 account, **no** service and **no** `DefaultStore`. Sections 6 and 7 verbatim from `tier-profile-forcepst.prf`. **Imported by Outlook on `OutlookAI-Indexed`, 2026-09-24.** |
| `guest/Build-Corpus.ps1` | plan, probe, build, census - with the committed parameters as defaults. **Run many times; it works.** It REFUSES EARLY, before anything touches COM, unless three preconditions hold: the default profile has no **mail** account, Outlook is already running and warm, and **`ImportPRF` is not set** (added 2026-09-24, §4b-i: fail-closed, and `-SkipPreflight` does not skip it). The first two were unchecked until the only build that ever succeeded was found to have satisfied both BY ACCIDENT - which cost five failed builds. It refuses and prints the remedy; it deliberately does NOT fix either condition, because silently rewriting the default profile changes the machine out from under the next step. **First guest run of the preflight, 2026-09-24 from CP-05:** with the tier profile default and Outlook closed it refused with both reasons and wrote nothing (manifest hash, corpus `.pst`, registry unchanged - only its own log); **and it refused the real corpus profile too** - it counted every entry of the account-manager key, and Outlook lists the profile's data file and address book there. Fixed to count mail accounts only, with the measured shapes pinned in `-SelfTest` (81 assertions). **After the fix, from a fresh CP-05** (`CorpusProfile` default, Outlook up 208 s) the preflight passed and the whole pipeline ran against that guest's existing corpus and exited 0: both probes verified, `created 0, already present 20,000, failed 0`, and the census found every ordinal exactly once, in the folder the plan names. With `ImportPRF` set it refused with three reasons, and with `-SkipPreflight` it still refused, on that one. **Guarded since 2026-09-24** (`Assert-TestbedGuest`): it used to rely on the preflight and the tool's own store guard to keep it off the workstation, and `-SkipPreflight` removes the first; now it refuses anywhere but a guest before the log, the expectation sheet, the preflight or the dry run - proven on the workstation - with only `-SelfTest` ahead of it. **And at 160,000 items on `OAI-INDEXED`, 2026-10-03** (runbook §4.2d): `-Store 'Corpus A' -CorpusId vm-indexed -Seed 7777 -Anchor 2026-10-03 -Count 160000`, at `-RunLevel Limited` against an unelevated Outlook, into a new store that is not the profile's default - placement `PostAsNote` into visible stand-ins, dates `PropertyAccessorDates` - `created 160,000 ... failed 0` in 01:20:53 (33.0 items/s), both censuses clean, 1 h 34 min from plan to the second census. Its output is captured per verb, so a long build shows nothing until it ends; the manifest, flushed per item, is what to watch. |
| `host/Get-MailSinkMedia.ps1` | Stages the mail sink on the host: downloads the pinned Inbucket release zip and the checksums file its maintainers attach to the release, and calls it staged only when three values agree - the file's SHA-256, the maintainers' published line for it, and the hash this repository recorded in `MEDIA.md`, which it also checks is still the one this script holds. A download lands under a temporary name and is renamed only once it verifies; it refuses a destination inside the repository that is not under `.work`. Prints the `Copy-ToGuest.ps1` lines. **RUN 2026-09-24 on the host under Windows PowerShell 5.1: `STAGED AND VERIFIED`**, both from a hand-staged copy and from its own `-Execute` download; `-SelfTest` passes under 5.1 and 7. |
| `host/Publish-LiveTierPayload.ps1` | **RUN 2026-09-17, first time, and it worked** - 21 s, 5 projects, 54 packages / 75.7 MB, feed check green on all five with every other source cleared. Stages the two halves an SDK does **not** buy, because the guest has no network and no clone: the suite's source as a `git archive` of a **named commit** (not the working tree, so no stale `obj/` carrying the host's package paths), and every NuGet package in the restore closure as an offline folder feed. It then re-restores the whole suite through a config that clears every source and fallback folder, so a feed short of one transitive package fails **on the host** rather than after 300 MB of copy-in. Host-only, so it takes no VM name. |
| `guest/Install-DotnetSdk.ps1` | Installs the .NET SDK from **staged** media - never a download - pinned by SHA-512, with the hash **mandatory and undefaulted**: a number nobody has compared against anything reads as verified. `-Verify` is four rungs rather than a read-back, because an installer exiting zero is not a machine that can run the suite: an SDK matching `-ExpectedSdkVersionPrefix` (`11.` by default since 2026-11-18, Q172) answers with an x64 RID; a throwaway project for that major, with no package reference, restores, builds and **runs** by that SDK - a `global.json` in its folder pins it, so a guest holding several SDKs proves the one asked for (which separates "SDK broken" from "feed missing"); `dotnet test --list-tests` discovers the real suite; and one pure T1 class actually executes. Four verdicts, only `TEST-READY` exits zero - and `INSTALLED`, from `-Execute -SkipVerify`, which only a frozen guest's new checkpoint uses: there every second before the checkpoint moves the frozen instant, so it is verified after (runbook section 4.12). Rung 4's filter is `Category!=Live` ANDed **in code**, and the script refuses a filter that is empty or mentions `Live`. **RUN 2026-09-17 on `OutlookAI-Indexed`: VERDICT TEST-READY** - 2,698 tests discovered, 17 executed, 0 failed, entirely offline. It reported `BROKEN` on the first attempt on a machine where everything had worked: `Start-Process -PassThru` leaves `.ExitCode` reading `$null` and every rung compared that against 0. The tell was an EMPTY exit code in the message, not a non-zero one. Fixed; see its banner. Reading `.Handle` narrowed that race without closing it: on 2026-11-18, on a saturated host, rung 1 read an empty code twice with the SDK listed below it. A rung passes on an unread code since then only when its own output proves the step - the SDK listed, the probe's sentinel, the tests counted - and says so; the failure message reads `(unread)`. **RUN 2026-10-03 on `OutlookAI-Build` (§1c)**: `-Execute` installed 10.0.401 in 84 s and `TEST-READY`, then `-Verify` from a new session after a graceful restart, `TEST-READY` again - 3,137 tests discovered at `e4b00fa`. Over PowerShell Direct it needs `Set-ExecutionPolicy -Scope Process Bypass -Force` first: a fresh guest's policy is Restricted on every scope, and the first attempt stopped on "running scripts is disabled". |
| `host/Invoke-TestsOnBuildVm.ps1` | **THE way the non-live suite and the script self-tests run (Q94, Q102; `AGENTS.md`)** - §1c. Tests one COMMIT - `-Ref`, positional, default `HEAD` of the checkout it runs from, so an agent tests its own worktree with no arguments - on `OutlookAI-Build`: `git archive` here, the runner lock, a lease, the base checkpoint `CP-04-SDK11-TEST-READY-UTC` restored and resumed, the guest's identity, time zone (UTC, Q126 (a)) and clock checked, the archive and `guest/Invoke-BuildVmRun.ps1` copied in and followed to the end, the results fetched, the checkpoint restored again and the VM saved. `-Filter` narrows the suite (ANDed with `Category!=Live` in the guest's code), `-SkipSuite`, `-SkipSelfTests` and `-SelfTestInclude` choose halves; results under `.work\build-vm-runs\<run>\` - `summary.txt`, `summary.json` (every list in it an array at every length), the TRX file and every log. Exit 0 pass, 1 fail, 2 does not build, 3 not tested, 4 refused. The guest's `run.json` and the TRX file decide wherever they came back - in its zip or, when it left none, read one by one with sharing - so an error on this side, a log held for a moment or a results file something else holds is no INFRA: proved 2026-10-03 on the run Q96 got as INFRA, which comes back FAIL with its log held 12 s and again with a results file held to the end (runbook §4.3, rows 21 to 25). **Since 2026-11-17 the VM is any member of the build POOL** - `OutlookAI-Build` and its clones, listed in `host/TestbedPool.ps1` and made by `host/New-TestbedClone.ps1` (§1c): a run takes whichever is free, one run per VM, each VM with an exclusive lock file of its own under `%SystemDrive%\OutlookAI-Testbed\build-vm\` (`OutlookAI-Build`'s still `runner.lock`, so an older checkout's run and a new one never share it), released by its process even if that dies; a caller queues while every member is busy, and `-VMName` pins one member. A lease taken on a VM by hand holds runs off that VM, and they take another. Every run starts a janitor - the same script, launched hidden through WMI so it outlives a caller that is stopped - which, if the run ends without its end line in `runs.log`, restores the checkpoint and saves the VM under the lock: proved 2026-10-03, the VM saved 22 s after its caller was killed mid-build (runbook §4.3). The revision's NuGet packages are ready before the VM is taken (`host/PackageFeedStore.ps1`, 2026-12-28), and the run adds to the VM's feed what that lacks; one the guest still misses gets the revision's closure staged here afresh by `host/Publish-LiveTierPayload.ps1`, once. The pool is a list, not a parameter, and every Hyper-V call targets the member the run holds - §4a says why that is not a default. **RUN 2026-10-03: `e4b00fa` - 3,005 total, 3,005 passed, 0 failed, 0 skipped, and all 18 self-tests passed, in 4 min 05 s.** `-SelfTest` pins the TRX reader, the verdict table, `summary.json`'s shape, the VM-name allowlist, that no command here stops, removes or checkpoints a VM, that this file, the guest script and `testbed.json`'s `buildVm` agree, and - on scratch files it locks itself - that a held log reads as Busy and never throws. |
| `host/RunCopies.ps1` | **What a test run leaves on this host that its commit can make again, and how it goes (2026-12-26).** Not run on its own: dot-sourced by both runners and by `host/Clear-RunCopies.ps1`. The list of a run's copies, the lock a run holds on its folder while it goes, and the removal: only the named paths, never through a link, at any path length, a file in use left and reported, a build tree unregistered through `git worktree remove` and left when it holds work or somebody locked it. Its banner says why the copies of a run that did not pass are kept for an hour, and why every checkout is cleared. |
| `host/Clear-RunCopies.ps1` | **The same by hand (2026-12-26)**, for every checkout, for one (`-RepoPath`) or for runs moved elsewhere (`-RunsRoot`). Says what would go; `-Execute` removes it; `-KeepMinutes 0`, with one of those two only, takes the last hour's runs too. `-SelfTest` holds `host/RunCopies.ps1` to its rules on scratch folders, a junction, a long path and a file in use among them, and both runners to using it. |
| `host/Invoke-LiveTierOnGuest.ps1` | **THE way the live tier runs on a test guest** (2026-10-03, §4c): ONE call builds a commit's payloads and the guest's settings on this host, waits for the guest's lease (never taking over one somebody else holds), restores the checkpoint and stages the suite, proves it TEST-READY, then - from the guest's FROZEN checkpoint, its default since Q130 (a) - runs `host/Set-GuestClockFrozen.ps1 -Verify`, stops unless it says `FROZEN`, and starts Outlook NOT elevated on the tier profile (`guest/Start-OutlookUnelevated.ps1`), or from any other checkpoint restarts the guest gracefully and runs step 9a, runs the suite at `-RunLevel Limited` with the per-run opt-in and the guest's derived filter, fetches the TRX file, the console and VSTest's logs, and on every path restores the resting checkpoint, stages the settings on it, SAVES the guest and releases the lease. The exit code is the verdict (0 pass, 1 fail, 2 build, 3 not tested, 4 refused) and `summary.txt`/`summary.json` in `.work\guest-live-runs\<run>\` say why; the suite's artifact sweep, its count-tripwire census and Outlook's crash count are verdicts too. **Every call into the guest reads the guest's UTC time and time zone first and last** (2026-11-18, stream K: a frozen guest's clock jumped two hours forward during the suite in two Q149 runs), set beside this host's clock in `guest-clock.log`; a call over which the two ran more than 60 s apart, or the zone changed, is a warning in `run.log`, `summary.txt` and `summary.json`, and changes no verdict. `-GreenCheckpoint` checkpoints a green run; `-RestOnGreen` is refused from a frozen checkpoint. **`-Kind Indexed` or `-Kind Unindexed` (2026-11-17) takes whichever guest of that kind is free once the payloads are built** - the source, or one of its clones (`host/TestbedPool.ps1`), a clone only while the host has its memory and 16 GB to spare - each lease taken in one step with reading it, so two runs never take one guest; a clone runs exactly as its source, with its source's settings, opt-in and frozen record. Only the two test guests and their clones; nothing runs on this workstation. `-SelfTest` pins its pure parts and the constants it copies, and runs on the build VM with every other self-test. `-SharedMailboxSeeds` and `-SharedMailboxName` are the two Exchange VM runs in a mailbox that is not one of the user's own accounts (2026-12-28, §4e). |
| `host/PackageFeedStore.ps1` | **The NuGet packages a revision needs, ready before a run takes a machine (2026-12-28).** Not run on its own: dot-sourced by the runners. `Get-PackageFeed` copies them from `.work\package-feeds\` of the main checkout, or stages them with `host/Publish-LiveTierPayload.ps1` - after the testbed's gate, one run a key at a time - and stores them. The key is the git ids of every project, property, target and NuGet file of the commit, the SDK's version and the staging script's text; the record holds the archive's SHA-256, and each copy is hashed before it is used. The machine's own offline restore still decides. `host/Invoke-TestsOnBuildVm.ps1 -SelfTest` pins the key, a changed archive, a key that only begins alike and what is added to a machine's feed. |
| `host/TestbedPool.ps1` | **The pools** (2026-11-17, the maintainer: *"try to parallelize as much as possible"*): which VMs are copies of which - `OutlookAI-Build` with `OutlookAI-Build2` and `OutlookAI-Build3`, `OutlookAI-Indexed` with `OutlookAI-Indexed3`, `OutlookAI-Unindexed` with `OutlookAI-Unindexed3` (Indexed2 and Unindexed2 until the move to .NET 11, Q172) - and whether the host has the memory to start one more: a pool's first member runs whenever it is free, any other only while the host's available memory - kernel32's `GlobalMemoryStatusEx`, no WMI, since 2026-11-18; `Win32_OperatingSystem.FreePhysicalMemory` before - covers its startup memory plus 16 GB kept for the maintainer. **And how a run waits without asking Hyper-V** (2026-11-18): the queue of ticket files in `%SystemDrive%\OutlookAI-Testbed\queue\` that both runners and the clone maker wait in, first come first served per VM (`Join-TestbedQueue`, `Get-TestbedQueueTurn`), the sleep until a lock's owner file, a lease or a ticket changes or 30 s pass (`Wait-TestbedChange`, a FileSystemWatcher), and the narrow CIM queries on one kept session for what a run must ask Hyper-V - its VMs' ids once (`Get-TestbedVms`), then a VM's state (`Get-TestbedVmStateById`, `Msvm_ComputerSystem.EnabledState`) and heartbeat (`Test-TestbedHeartbeat`, `Msvm_HeartbeatComponent.OperationalStatus`) by id - never `Get-VM` or `Get-VMIntegrationService`. The live runner and the trust-removal probe ask them by the guest's name - `Get-TestbedVmId`, `Get-TestbedVmState`, `Wait-TestbedHeartbeat` - and restore a checkpoint over a guest through `Restore-TestbedCheckpoint`, which saves a running guest first. Dot-sourced by both runners, `host/New-TestbedClone.ps1`, `host/Set-GuestClockFrozen.ps1` and the idle-saver, so they cannot disagree; `host/Invoke-TestsOnBuildVm.ps1 -SelfTest` holds it to `testbed.json`'s `vmPools`. Never `OutlookAI-Exchange`. |
| `host/New-TestbedClone.ps1` | **Makes a pool's clones** (2026-11-17): the source's runner checkpoint - the build VM's base, an Outlook guest's frozen checkpoint - exported once with `Export-VMSnapshot` (its disk chain merged, its memory and clock kept), imported per clone with `Import-VM -Copy -GenerateNewId` into folders of the clone's own, renamed in the import report before it is registered, set to the testbed's VM settings and checkpointed, still saved, under the source checkpoint's name; the export deleted. Holds the source's lease while it exports - and the build runner's lock, waited for at the head of the testbed's queue (`host/TestbedPool.ps1`, since 2026-11-18; asked for every quarter second before) - and lets both go before the imports. Refuses `OutlookAI-Exchange` by name, any name `host/TestbedPool.ps1` does not list in the source's pool, a VM or folder that exists, and a drive without room for the export and every clone plus 60 GB. Dry run by default; `-Execute`. A clone keeps its source's computer name, SID, account, stores and loopback sink: none of them has a network. Prove a clone with a run that names it, then record it in `testbed.json`'s `vmPools`. `-SelfTest` pins the refusals, the paths, the checkpoint each source is cloned from and that the file never starts, stops, removes or restores a VM. |
| `guest/Set-OutlookCrashDumps.ps1` | **A full crash dump of `OUTLOOK.EXE` (and `WINWORD.EXE`), kept in `C:\OutlookAI-Q5\crash-dumps` (2026-10-04).** Windows Error Reporting's own `LocalDumps` key - `DumpType` 2 (full), `DumpCount` 10 - and the folder, Authenticated Users Modify, because Outlook runs NOT elevated; nothing installed. `-Execute` (elevated) writes them and verifies, `-Verify` says `ARMED` or `NOT-ARMED` and names what is missing (Windows Error Reporting itself disabled included), `-Prove` crashes a throwaway copy of `rundll32.exe` on `DebugBreak` - never Outlook - and waits for its full dump, run as Outlook runs (`-RunLevel Limited`). `host/Invoke-LiveTierOnGuest.ps1` runs `-Execute` at every run after the restore - its own checkout's copy, so an older commit under test is dumped too, and no checkpoint had to change - and fetches every dump into the run's `dumps\` before the guest rests; `-ProveCrashDumps` adds the proof. Runbook section 4.6. | guest |
| `guest/Set-GuestClockHold.ps1` | **Holds a frozen guest's clock for a whole run** (240 (a), 2026-12-15): turns off Windows' own hourly check of the clock against the VM's hardware clock, which follows the host's real time and jumped every run that lasted 38 to 54 minutes past its restore - `SetSystemTimeAdjustment` at the normal rate, the one call measured (runbook section 4.5c). `-Execute` (elevated: session 0 over PowerShell Direct) and reads it back, `-Verify` reads only, `-SelfTest` compiles the calls and reads the state without changing it. The live runner stages this checkout's copy and runs it after every restore of a frozen checkpoint, and runs no tests when it did not take. |
| `guest/Watch-OutlookFirstChance.ps1` | **The hunt's debugger: one full dump of `OUTLOOK.EXE` at the first first-chance access violation in `mso40uiwin32client.dll` (2026-11-18).** Two crashes in that module left no dump under armed `LocalDumps` (runbook section 4.15); a debugger is told of the access violation before any handler runs, so its dump cannot be lost in Windows Error Reporting. Windows' own debugging API through `Add-Type`, nothing installed. Attached to every `OUTLOOK.EXE` of its own session as it appears, with kill-on-exit off, so Outlook outlives it; every exception but the attach's breakpoint goes back to Outlook unhandled; it writes `OUTLOOK.EXE.<pid>.firstchance.dmp` at the hunted access violation and `OUTLOOK.EXE.<pid>.secondchance.dmp` at any second-chance exception, one of each per process, and logs what it saw. It never kills, suspends or writes to Outlook, and refuses any machine but a test guest, the Exchange VM included. Only `host/Invoke-LiveTierOnGuest.ps1 -HuntFirstChance` stages and starts it - no other run has a debugger attached. `-SelfTest` is pure: it compiles the debugger and pins its decisions. | guest |
| `host/Read-CrashDump.ps1` | **Reads a crash dump with nothing but Windows (2026-10-04).** The exception (named; for an access violation, read or write and where), the faulting module and offset, the faulting thread's stack UNWOUND by Windows' own `dbghelp.dll` (`StackWalk64`, fed the dump's memory and each module's `.pdata`) and cross-checked by a return-address scan, the C++ class of every object a register or stack slot points at (MSVC RTTI in the dump's memory), every other thread's top frames, and each faulting module's version and PDB identity. Frames are named by export where the function is exported, else module+offset - no symbols are fetched, and the Debugging Tools for Windows would need a Dependencies exception. Read-only. `host/Invoke-LiveTierOnGuest.ps1` runs it on every dump it fetches. Runbook section 4.6. | host |
| `guest/Invoke-BuildVmRun.ps1` | The guest half of a build-VM run, copied in by `host/Invoke-TestsOnBuildVm.ps1` for every run and started detached over PowerShell Direct: expands the archive, restores from the offline feed only (a missing package is `PACKAGES-MISSING`, by id, and so is one the feed has only in another version than the revision asks for, NU1603), builds Release, runs `dotnet test --filter Category!=Live` (ANDed with the request's filter in code, with a hang timeout) into a TRX file - the whole suite, since 2026-12-28, as two such runs side by side, the namespace `T3` and all the rest, a TRX file each - and beside it, below normal priority and in a second copy of the archive (`src-selftests`), every script under `Testbed\` and `Tools\` that declares `[switch] $SelfTest` - found by the syntax tree, run in Windows PowerShell 5.1, one process each - and writes `run.json`, zips the results and writes `done.txt` last. A zip that fails part-way is removed, so the host reads the results one by one instead of taking the files it got for all of them, and its log is appended through a stream shared for reading and writing, never `Add-Content`, whose handle shuts the host's reader out (both measured 2026-10-03). Every program it starts writes to a file and has a time limit; one that outlives it is stopped with its whole tree. Samples memory every 5 s into `memory.csv`. Its guard is stricter than the other guest scripts': `vmadmin` AND the computer name `OAI-BUILD` exactly. A self-test that needs the machine to itself (`$SelfTestsAlone`) waits until the suite has ended, and the zone pass comes last, alone. Makes an empty `.git` at the root of the self-tests' copy, for `host/New-LiveTestSettings.ps1 -SelfTest`. **RUN 2026-10-03 on `OutlookAI-Build`, inside the runner's runs.** `-SelfTest` pins the filter composition, the request reader, the missing-package parser, the self-test discovery, the verdict table, the guard's shape, the shared log writer and the partial zip's removal. |
| `host/AddInBuild.ps1` | **Not run on its own: dot-sourced** by the two scripts that may build the add-in (Q81 rule 2), `host/Publish-AddInPayload.ps1` and `Tools/Switch-AddInBuild.ps1`, after `guest/ScriptHelpers.ps1` (Q154, the survey's P07, 2026-11-20). The three build guards and everything around them, in one copy: guard 1's chain without `RegisterOfficeAddin` and its proof from MSBuild's own evaluation, guard 2's stand-ins for the three registry-writing VSTO tasks and their proof from the detailed build log, guard 3's snapshot of the host's registry and certificate stores and the search for a build's trace in it, the MSBuild command line - which pins `BuildingInsideVisualStudio` to false for both builds - the refusal of a path MSBuild would split, the throwaway certificate's removal from every store, and D7 (c), the stand-ins compared with Visual Studio's own VSTO targets (`-CompareInstalledTargets` of either script). It defines the values those rest on, `$PrepareForRunChain`, `$StandInTasks`, `$WatchedRegistry` and `$WatchedCertStores`; each script keeps its stand-ins' sentinel, its throwaway certificate's subject and its `-MSBuildPath`, and hands the functions its own name. `Tools/Checks/check-powershell-51.ps1` check 4 holds each function to one copy. |
| `host/Publish-AddInPayload.ps1` | Builds the Outlook add-in on the HOST from a **named commit** (a `git archive`, never the working tree), compiles the product's own `Installer.iss` around it, and stages `AddIn.zip` plus a manifest pinning every hash the guest checks - including the two contract files the add-in and the server agree through, so the guest can tell whether the add-in it installs writes the names the suite reads. **Since Q167 (a), 2026-11-18, it restores first**: the add-in references `OutlookAI.Core`, whose packages that brings, and the payload carries `OutlookAI.Core.dll` and `System.Reflection.DispatchProxy.dll` beside `OutlookAI.dll`; a commit from before restores nothing (`14907d3`: "Nothing to do"). **A plain build of a VSTO add-in REGISTERS it on the machine that builds it** (`RegisterOfficeAddin` rewrites `HKCU\...\Outlook\Addins\OutlookAI` to point at the build output; `SetInclusionListEntry` writes a trust entry), so on the maintainer's workstation it would silently repoint his own Outlook. (Since Q81, 2026-09-27, `OutlookAI.csproj` itself stops that outside Visual Studio; the guards stay, because this script also builds commits from before that change.) Three guards: the registration target is taken off the chain by a global property; the three registry-writing VSTO tasks are replaced by logging stand-ins (`Override="true"`); and the host's watched keys and certificate stores are snapshotted before and after, with any trace of the build a failure. Signs with a throwaway self-signed key deleted before it exits. Version 99.99.99.0, so the add-in's updater never replaces it. **`-WithServer` (Q172, 2026-11-18)**: the installer carries the MCP server and `OutlookAI.RuntimeSetup`, the helper that puts the server's private .NET runtime in place, as a release's does - for a test of the installed product on a guest; a release publishes both anyway. **RUN 2026-09-24 on the maintainer's workstation, three times.** Run 1 refused twice over, both correctly: a `%3B`-escaped target list named one bogus target (MSB4057), and guard 3 caught the throwaway certificate left in `Cert:\CurrentUser\CA` - `New-SelfSignedCertificate` puts a copy there - which was removed and is now cleaned up by the script. Runs 2 and 3: built in 4 s with 0 warnings, both stand-ins logged, registration never scheduled, **376 host lines identical before and after**, installer 41.1 MB. `-SelfTest` 96 assertions, 0 failures, under 5.1 and 7, and each of four rules broken on purpose in a scratch copy was caught. **No guest has installed its payload yet.** |
| `guest/Install-OutlookAIAddIn.ps1` | Puts that payload on a guest and **proves the exact registry state the live tests read**, not that an installer exited 0. **Two phases since 2026-10-03 (Q100, option 3), both through `guest/Register-InteractiveTask.ps1`, at different run levels** - each refuses session 0, a running Outlook, a 32-bit shell, any machine that is not a guest, and the other phase's token. `-Phase Install` (elevated, the task's default) installs the VSTO runtime from staged media (a silent `Installer.iss` skips it), runs the product's installer `/VERYSILENT`, writes the VSTO inclusion-list entry the trust prompt would have written (key path and value names from Microsoft's Japan Office support blog, format from the entry of that shape on the host, comparison rule from the runtime's own IL), sets `VSTO_LOGALERTS=1` and records what it installed and when - and never starts Outlook, so it ends `INSTALLED-NEVER-RAN`. `-Phase FirstRun` (`-RunLevel Limited`) installs and writes nothing: it checks the add-in is installed and trusted, starts Outlook once over COM in a watchdogged child job, reads that Outlook's token and fails an elevated one, and requires `HKCU\Software\OutlookAI\Tuning` to have been written AFTER that start - and the add-in to answer a call into it. `-Execute` alone is refused; `-Verify` also reads the install record, so a state older than the last install is not `ADDIN-READY`. Mirrors `HealthReporting.ReadTuningState` down to value types (a REG_QWORD 1 is NOT managed), snapshots the index exclusion before and after, and compares the add-in's contract files with the suite's. Four verdicts; only `ADDIN-READY` exits 0. **RUN 2026-09-24 on `OAI-UNINDEXED`, payload from `fe65ced`: `ADDIN-READY` at the first `-Execute`** - the VSTO runtime installed (v4R absent before, `10.0.60917` after; Office LTSC 2024 brings only v4 `10.0.60910`), the add-in wrote its tuning state 3.5 s after a COM start that took 3.2 s, and connected and answered; no dialog; index exclusion unchanged - **and again after a graceful restart**, keeping the existing trust entry and not reinstalling the runtime. Its guest `-SelfTest` died on first contact when staged at `C:\OutlookAI-Q5` (an empty repository path handed to `Join-Path`); fixed, it now skips the 30 source-reading checks there. Those runs were of the single `-Execute` the two phases replaced; **the phases have not run on a guest yet**. `-SelfTest` 168 assertions on the host under 5.1 and 7 (2026-10-03), seven of them reading the script's own syntax tree: the install phase reaches no Outlook start, the first-run phase no installer and no registry, environment or file write, and each refuses the wrong token before anything else. |
| `guest/Invoke-GuestMeasure.ps1` | The measurement driver, recovered from the guest. Produced the numbers now in `Docs/magic-numbers.md`. Its sweeps measure only an UNINDEXED corpus: an indexed store is swept from its index frontier, so on `OutlookAI-Indexed` they read 12 items across five stores (`Docs/live-tier-on-the-vm.md` section 4.2e). |
| `guest/Measure-FolderIdResolution.ps1` | **The folder-ID follow-ups' probe (Q131-Q136; stream K, 2026-11-18), read-only - run on `OutlookAI-Exchange` 2026-11-18, the results in `Docs/live-tier-on-the-vm.md` section 4.9.** Run in session 1 through `guest/Register-InteractiveTask.ps1 -RunLevel Limited` with Outlook already running - it attaches and never starts one, unless `-StartWithNoWindow` asks for a cold read (Q216 (5)): then, with no Outlook running, it starts one through the class factory with no window, logs on to the default profile, waits for the store list to stand still, and times each store's first top-folder read; `-HostCut <folder>` adds a read with the server unreachable, the host disconnecting the VM's network adapter between two markers in that folder. `-Section Roots` times what `OutlookComSession.GetStoreDetails` pays to read each store's top folder and compares the stores' StoreIDs and top-folder provider UIDs; `-Section FolderIds` opens each Exchange top folder's id, and the same id with its counter set to FF, with `GetFolderFromID` alone and beside every store's StoreID, and says in which store entry it opened and what the folder answers; `-Section IndexHits` reads the test account's newest index rows and what the index-hit locator's subject-and-time probe finds for each. Names, StoreIDs, UIDs, entry ids and subjects are compared through short hashes, never printed. `-SelfTest` pins the pure parts and that nothing in it changes anything. Guarded (`Assert-TestbedGuest`): stage `guest/OutlookMapiInterop.ps1` and `guest/StagedLiveTestSettings.ps1` beside it. |
| `guest/Measure-SweepCost.ps1` | Per-folder / per-item sweep cost, out of band. **Reconstructed; first run 2026-10-03** on `OutlookAI-Indexed` against Corpus A, which found and fixed two faults - it resolved default folders with the call that creates them, and PowerShell unrolled every COM collection it returned - see its banner and `Docs/live-tier-on-the-vm.md` section 4.2e. It now finds folders the shipped sweep's way and times the corpus builder's stand-ins separately, labelled. Pass `-WindowDays` on Corpus A: its 7-day window empties on 2026-10-09. **Guarded since 2026-09-24**: read-only, but binding Outlook on the workstation opens the real profile, so it refuses there before touching `-OutFile` or COM (proven on the workstation). |
| `guest/tier-profile.prf` | **RETIRED 2026-09-24 - not a route; `New-TierProfile.ps1` refuses it, and any template carrying a PST service or `DefaultStore`, before writing anything.** One named Unicode PST plus one POP3 account, with `[General] DefaultStore` pointing at the PST. It WAS imported - on `OutlookAI-Indexed`, 2026-09-15 - and left the account's `DeliveryStore` NULL: `DefaultStore` binds the profile's default store, not the account's. Kept as evidence rather than deleted: it is what showed a `.prf`'s `[ServiceN] Name=` carries an exact display name, `@` included (§6 item 10), and `New-OutlookProfile.ps1` builds its PST service blocks from it. |
| `guest/New-TierProfile.ps1` | Creates the tier profile by importing that .prf, then reads the profile hive back and asserts whether Outlook honoured it. Modes: dry run, `-Execute`, `-Verify`, and (2026-09-24) `-SelfTest`. **RUN ON BOTH GUESTS 2026-09-15/16 AND IT WORKS** - first attempt on the second guest, from the committed scripts. Its `-Verify` had a bug worth knowing about: it read the legacy Windows Messaging Subsystem hive and so reported a WORKING route dead five times while its own dump contradicted it. Fixed. **2026-09-24:** the profile it built answered the `ImportPRF` question after the fact - set 19:54:37, gone ever since, Outlook removed it (§4b-i); `-Verify` now removes a lingering one naming the tier `.prf`, but only once the import has run; it carries the `vmadmin` guard it lacked (it writes the Setup key) and so needs `guest/OutlookMapiInterop.ps1` staged beside it; and its account check counts **mail** accounts, not every entry, and no longer fails the working `ForcePSTPath` route for having no `tier.pst`. **Later on 2026-09-24 it became the whole route rather than half of it:** the forcepst template is the default, `-Execute` writes `ForcePSTPath` (REG_EXPAND_SZ, read back) - which nothing under `Testbed/` set before; hand-run scratch did, and wiped part of the Outlook key doing it - a template naming a PST service or `DefaultStore` is refused before any write, and `-Verify` checks that the delivery store, read out of the account's own EntryID, is the one PST in the profile, under `ForcePSTPath`. Proven from `CP-02` in both orders, by the scripts alone (§1: tier first binds at the first start; corpus first left the account unbound until the next one, and `-Verify` said so). **And `-StoreSinkPassword` (2026-09-24):** with the sink up, Outlook holding no POP3 password PROMPTED at every start and never connected, so this seals one - `POP3 Password`, `0x02` plus a DPAPI blob of a NUL-terminated UTF-16LE value, the community-documented layout - into every account of the profile that polls the sink; proven by the sink's debug log (`read USER tier`, `read PASS any-value`, `Processing deletes mailbox=tier`) with no dialog left on screen, and `-Verify` now fails a sink account without one. `-SelfTest`: 55 assertions. See its banner and §5c. |
| `guest/Set-AccountWizardClassic.ps1` | Restores Outlook's classic account wizard and stops AutoDiscover reaching the network. Prerequisite for the UI Automation route. **Guarded since 2026-09-24** (it wrote 18 HKCU values, half under Policies, on any machine). **The registry half ran on a guest the same day** - 18 values written and read back, idempotent, reverted - but **whether Outlook then shows the classic wizard is still unverified**: nobody has opened the Mail applet afterwards. |
| `host/Get-ExchangeCredential.ps1` | **The Exchange VM's credential (Q108), and nothing else reads it.** Reads `live-fixtures/exchange-credentials.json` - the maintainer's, gitignored, DPAPI CurrentUser - in memory, at the moment of a sign-in: `-TotpCode` returns a fresh six-digit code (RFC 6238: HMAC-SHA1, 30 s, from .NET's own HMACSHA1) and never the secret; the default returns the account and the password as a SecureString. Refuses a URI asking for any other algorithm, digit count or period. `-SelfTest`: the RFC 4648, RFC 4226 and RFC 6238 test vectors, never a real secret. |
| `host/Invoke-ExchangeSignIn.ps1` | **Signs the Exchange VM's Outlook in** - a new profile's first account (`-Mode NewProfile -StartOutlook`) or a lapsed token (`-Mode Reauth`) - by typing the address, the password and, if asked, a TOTP code through the VM's synthetic keyboard, only after the guest half reports the focus held on the right field (§1d). Declines device registration. `-Mode Preflight`, before every live run, types nothing: it brings Defender's signatures up to date - stale ones bring back Outlook's Object Model Guard prompts, which hang a run - and reads the sign-in back. An account Outlook holds disconnected after refusing its .ost as an old copy - Office's alert, OAlerts event 300, since the running Outlook started - it names `OLD-OST`, with the set-aside as the remedy: no sign-in has lapsed, and Reauth finds no page to answer (2026-11-18). Refuses any VM but `testbed.json`'s `exchangeVm`. RUN 2026-10-03: the account added from `CP-02` in 2 min 51 s, `SIGNED-IN`, cached; the preflight 0x061100, `SIGNED-IN`. **Outlook on the web (Q161 (c), 2026-11-17):** `-Mode OwaSignIn -Account <the test account>` opens it in an InPrivate Edge window on the guest and signs in the same way - the address, the password and a TOTP code typed from the host after the guest holds the focus on the right field - and answers "Stay signed in?" with No; `-Mode OwaSignOut` signs out through Outlook on the web and closes every InPrivate window. Both refuse any account testbed.json does not record as the hub. The VM is restored to its checkpoint afterwards (Q161 (c)), and its .ost files set aside with it, as after every restore outside the runner. With `-Account` the preflight asks about that account alone; and an account Outlook adds without a sign-in page, because Windows still holds its sign-in, is taken as it is (2026-12-28). |
| `guest/Connect-ExchangeAccount.ps1` | The guest half of that sign-in, in session 1 at `-RunLevel Limited`: finds each page (Outlook's NetUI account setup through MSAA, the Microsoft sign-in's web page through UI Automation), focuses and HOLDS the one field the host types into, invokes a named control, and `-Step Verify` reads over COM whether the account is signed in and cached. Never receives, holds or writes a secret. `-Step Inspect` dumps the dialogs, never an Outlook window that can show mail. With `-Browser` (2026-11-17) every step reads the InPrivate Edge window instead of Outlook's, finds the web page's address box by its id `i0116`, and adds `-Step OpenBrowser` and `-Step SignOutBrowser`. |
---

## 5c. The last three scripts are an EXPERIMENT, not the supported path

Step 7 above still says "by hand", and it still means it. `New-TierProfile.ps1`,
`Set-AccountWizardClassic.ps1` and `Dump-UiaTree.ps1` exist because creating a POP3 account
programmatically turned out to have no proven free route - the object model is read-only for
accounts, Extended MAPI can no longer create POP3 services, and the one component that can is
excluded by the repository's Dependencies rule. They are the two remaining candidates, written so
that a guest can settle them in one checkpoint cycle each.

**ONE OF THEM RAN, AND IT WORKED - so this section is no longer three unrun experiments.**
`New-TierProfile.ps1` built the tier profile on BOTH guests (2026-09-15/16), first attempt on the
second guest from the committed scripts, untouched by hand - and since 2026-09-24 it needs no
hand-run step at all (§1 step 4c). `Set-AccountWizardClassic.ps1` has run only its registry half
(2026-09-24: written, read back, reverted); whether the classic wizard then appears is still
unlooked-at. `Dump-UiaTree.ps1` has never run. Each carries a banner saying which, and each
verifies its own result and exits non-zero rather than reporting a success it did not check.

**Of the two questions that decided this, one is answered:**

* ~~**Does Outlook 16.x process a .prf's internet-account sections at all?**~~ - **YES, MEASURED
  2026-09-15.** Every literal POP3 .prf Microsoft ever published is 2000-2007 era, so this was a
  complete absence of evidence rather than evidence of breakage. The profile Outlook built carries
  a genuine POP3 account: `clsid={ED475411-...}` = `CLSID_OlkPOP3Account`, with the sink's host,
  user and address all landed from section 5. What a `.prf` still **cannot** do is bind the
  account's delivery store - `PROP_ACCT_DELIVERY_STORE` is a binary EntryID and an INI file is
  text - and the way around that is measured too: name no PST service, set `ForcePSTPath`, and let
  Outlook MINT the store, because a store Outlook mints is a store Outlook binds. That is
  `guest/tier-profile-forcepst.prf`.
* **Does the classic account wizard expose non-empty, numeric `AutomationId`s?** **Still open, and
  now much less urgent** - the PRF route works, so the UI Automation route is a fallback nobody
  needs yet. If the ids are non-empty the `Dump-UiaTree.ps1` output *is* the specification for a
  driver; if they are empty or the framework reports `DirectUI`, that route is dead for a
  PowerShell 5.1 client and no driver should be written.

**And there is a third answer, which is to need less.** Most of what the POP3 account was for is
satisfied by *any* account whose SMTP address matches - the product never reads
`Account.AccountType` - and most of the rest is seedable by writing into a PST directly, which the
corpus generator already does. The analysis behind all three, with a source for every claim, is in
`Docs/research/pop3-account-routes.md` - it was gitignored scratch when this paragraph was written
and has since been moved under `Docs/`, which is where it now lives.

---

## 5b. Idle VMs are SAVED, so the host gets its resources back

The testbed VMs are not left running. A scheduled task saves any testbed VM nobody is using,
and this section is the contract for it.

**On the maintainer's workstation this is in force since 2026-10-03, at his request** (`AGENTS.md`,
"Test VMs stay saved unless in use"). `OutlookAI-TestbedIdleSave` is registered there, and every
testbed VM is set to `AutomaticStartAction Nothing` and `AutomaticStopAction Save` -
`host/New-TestbedVm.ps1` makes new ones that way - so a host restart leaves each VM saved rather
than booting it. The task is the backstop: whatever starts a VM holds a lease while it uses it,
saves the VM when a long gap without guest work comes, and saves it and releases the lease when
it is done.

**Saving a FROZEN guest is harmless to its clock** (Q130 (a), section 4c). A saved guest's clock
stops while it is saved and runs on from there when it resumes (`Docs/live-tier-on-the-vm.md` section
4.1f), so a run the saver interrupts carries on at the guest's own time, and the next run restores the
frozen checkpoint anyway. What a frozen guest must never have done to it is a restart or a cold boot,
and nothing in this section does either: the saver only ever saves, and a host restart leaves every
testbed VM saved (`AutomaticStopAction Save`, `AutomaticStartAction Nothing`).

**Saved, not paused, and the difference is the whole point.** `Suspend-VM` freezes a VM but
keeps its memory resident: the host gets its CPU back and none of its RAM. `Save-VM` writes the
guest's memory to disk and releases the RAM entirely, and resuming is still far faster than a
boot because the guest never shut down - Outlook is still running, the profile is still open,
the search service is still warm. Resources back plus a fast restart is the requirement, and
saving is the only thing that gives both. The cost is disk: a saved VM's memory file is roughly
its assigned RAM.

**"In use" is DECLARED, never inferred, and this is the part worth understanding before
changing anything.** The obvious signal - watch the guest's CPU - is wrong here in a way that
would be found as a mystery rather than as a bug. A live tier run is ~27 minutes of driving
Outlook through COM, and Outlook spends much of that waiting: on a store to open, a folder to
enumerate, a save to commit. A guest that looks idle for two minutes mid-run is entirely
ordinary. Saving it there suspends a COM call, and what the operator sees afterwards is a test
that timed out for no reason on a machine that looks fine.

So anything that intends to use a VM takes a lease and renews it while it works:

    Testbed/host/Set-TestbedLease.ps1 -VMName OutlookAI-Indexed -Minutes 45 -Reason 'live tier'
    # ... work, renewing before it expires ...
    Testbed/host/Set-TestbedLease.ps1 -VMName OutlookAI-Indexed -Release -Reason 'live tier'

`Set-TestbedLease.ps1` never takes or releases a live lease that its holder still has (2026-11-20):
it refuses, and says whose lease it is, who took it and until when. A lease is its taker's own by its
`-Reason`, as a run's is, so renew and release one with the `-Reason` it was taken with. A lease that
has expired, or whose process has ended - a run that was stopped, a host that restarted - is taken
over or released by anyone, and the runners take it over too, so a restart holds no run off until the
dead run's lease expires; a lease taken by hand, from a prompt rather than by a script, ends only when
it expires or is released with its `-Reason`. Until that day the script wrote over or deleted any
lease, and a live-tier run whose lease a person had taken stopped at its next renewal.

A VM is saved only when it is one of the named testbed VMs, is Running, holds no live lease,
and has been up past a grace period - so a VM someone has just started for work that has not
taken its lease yet is not immediately put back to sleep.

| Script | What it does |
| --- | --- |
| `host/Set-TestbedLease.ps1` | Take, renew or release a lease. `-VMName` is mandatory (§4a). Refuses to take or release a live lease whose holder still has it, and says whose it is and until when; `-SelfTest` holds that rule on a scratch directory, and checks every release a script makes gives its `-Reason`. |
| `host/TestbedLeasePath.ps1` | Where leases live, and how one is read. Dot-sourced by both sides so they cannot disagree. |
| `host/Invoke-TestbedIdleSave.ps1` | The saver. `-WhatIf` reports without changing anything. The one script here that keeps a VM-name default, because its `-VMName` is an allowlist rather than a target (§4a) - since 2026-11-17 every member of every pool in `host/TestbedPool.ps1` and `OutlookAI-Exchange`, so a clone is watched from the day it joins its pool. |
| `host/Register-IdleSaveTask.ps1` | Registers it as the invoking user at ordinary privilege, every 15 minutes. Needs local `Hyper-V Administrators` membership, **not** elevation - `Save-VM` does not require it, and a standing elevated task would outlive the reason it was created. |
| `host/TestbedLoad.ps1` | **The gate** (Q195 (e), 2026-11-18): the pause switch, the load limit - under 70 % busy over the last 30 s with work at normal priority or above, the VMs other runs took in the last 120 s counted at their size - and the files that hold them, `%SystemDrive%\OutlookAI-Testbed\gate\`. Dot-sourced by both runners, `host/New-TestbedClone.ps1` and `host/Set-TestbedPause.ps1`, so they cannot disagree. Reads Windows' processor counters `% Processor Time` and `% Priority Time` through `pdh.dll`, compiled by `Add-Type`, and sleeps between looks with `host/TestbedPool.ps1`'s wait on the testbed's files, 30 s at most. |
| `host/Set-TestbedPause.ps1` | **The pause switch** (Q195 (e)): `-On [-Reason <text>]` holds every new run back, `-Off` lets them start, neither prints the switch, the load, the runs that wait and the testbed VMs that run. Runs already going finish. `-SelfTest` covers the gate's decisions and files on a scratch directory and reads this machine's processor times once. |
| `host/Invoke-TestbedIdleSave.vbs` | The task's action: `wscript.exe` starts the saver with its window hidden from creation and waits for it. The task started `powershell.exe` directly until 2026-10-03, and every run opened a console window that took the maintainer's focus for 1-2 s. |

**The load limit and the pause switch (Q195 (e), decided by the maintainer 2026-11-18).** With every
pool member busy the host's 32 logical processors read 82 to 100 % busy (runbook section 4.7): his own
work slowed down, and every run took about twice as long. So a run starts only through a gate,
`host/TestbedLoad.ps1`, that every runner reads:

- **The pause switch.** When the PC is needed - for gaming, say:

      pwsh -File Testbed/host/Set-TestbedPause.ps1 -On -Reason 'gaming'
      pwsh -File Testbed/host/Set-TestbedPause.ps1 -Off
      pwsh -File Testbed/host/Set-TestbedPause.ps1          # is it on; the load; what waits and runs

  Runs already going finish: nothing is stopped, saved or killed. No new run starts until `-Off`.
  It is the maintainer's switch: an agent turns it on or off only when he asks for that in the
  current message. A file, `%SystemDrive%\OutlookAI-Testbed\gate\paused.json`, holds it - when it was
  turned on and the reason, not who - and one there that cannot be read counts as on.
- **The load limit.** A run starts only while the host's processors were less than 70 % busy over the
  last 30 seconds with work at normal priority or above. Work at low priority - a below-normal or idle
  program, a background thread of any other - does not count (question 268, decided by the maintainer
  2026-12-28): Windows takes a processor away from it as soon as anything else wants one. Every VM
  another run took in the last 120 seconds counts on top, at its virtual processors' share of the host
  (a build VM 12.5 %, an Outlook guest 18.75 %), because a new run's load takes that long to show:
  without it, every run that waited would start in the second the load dipped, and the host would be
  back at 100 %. The measurement is Windows' own `% Priority Time`, the
  share of time the processors ran threads that are not low priority; every line about the load gives
  `% Processor Time`, busy in all, beside it. Both include the VMs because this host runs the
  hypervisor's root scheduler; of the work of a VM that works hard only a third to a half counts, since
  for the rest Windows lets it give way to every other program (runbook section 4.13 has the
  measurements). Task Manager shows a higher
  figure, % Processor Utility, which weighs frequency boost in.
- **The processor budget** (237 (a), decided on the maintainer's behalf 2026-11-30). The test VMs in use may
  hold at most half of the host's logical processors together - 16 of the testbed host's 32, three eighths
  or 12 until 2026-12-28 - so a run starts only when its VM's virtual processors fit beside theirs: two
  Outlook guests and a build VM, or one guest and two build VMs, or three build VMs and the Exchange VM,
  but not more. In use is a testbed VM with a live lease, taken by hand or by a process that
  still runs: a run leases its VM before it starts it and until it has saved it again, so the leases
  are read, from their files, and Hyper-V is asked only once a run for each VM's size. Under the root
  scheduler Hyper-V's own processor caps and weights are not enforced, and a VM's virtual processors
  run above every program of the maintainer's for about half the time they work: the budget bounds how many
  run, and leaves him the other 16. Beside VMs at work on a full host four busy normal threads got 92 to 97 %
  of a processor each (runbook section 4.13). A VM may always start while no test VM is in use.
- **First come, first served, over all kinds of test VM** (2026-12-28). A run does not take processors of
  the budget that a run queued before it waits for, whatever VMs the two want. Before, whichever run
  looked first took what a build VM gave back, 4 processors, which is too few for an Outlook guest: a live
  run could wait for as long as build runs kept coming. An earlier run whose guests are all busy is
  passed over, and the later one goes on: the guest it waits for gives back what it needs.
- **A run passes one that waits only where that costs it nothing** (2026-12-28, decided on the maintainer's
  behalf). When a run queued before it cannot start yet, for the processors or the memory, a later run starts
  if, with it at work too, the waiting one still fits as soon as the first of the test VMs now at work is
  free: in use, less the smallest of them, plus the later run, plus the waiting one, is within the budget, and
  so with the memory. It holds for every run it would pass. With two Outlook guests at work, 12 processors, and
  a run waiting for a third, a build run goes: 12 - 6 + 4 + 6 is 16. With three build VMs at work it does not
  pass that run, 12 - 4 + 4 + 6 is 18, and 4 processors stay unused until one of the three is given back.
  Nothing starts above the budget by it. A run uses the code of its own checkout, so one from before this
  rule waits as it did.
- **Nothing holds the live runs' builds on this host apart**, and nothing needs to (measured 2026-12-28).
  A live run publishes the server, the tools and the suite here before it takes a guest, below normal
  priority like everything agents start here. On a full host six of those builds at once took 8 to 11
  minutes each, and one or two at once 3 to 11: one after another, six would have taken longer (runbook
  section 4.13).
- **The testbed's own load on this host runs below normal priority** (question 268, 2026-12-28), so that it
  gives way to the maintainer's programs. What an agent starts inherits that. Two things did not and now
  do: a build of the server's projects outside Visual Studio compiles in processes of its own instead of in
  the compiler server, which always runs at normal priority (`McpServer/Directory.Build.props`), and the
  build runner's janitor, which WMI would start at normal. A VM cannot be given a lower priority: Windows
  accepts one for its processes and goes on as before, and a busy VM took nothing measurable from a normal
  program beside it (runbook section 4.13 has the measurements).
- **The memory budget** (236 (d), decided on the maintainer's behalf 2026-11-30, and how it counts
  2026-12-15). A VM starts only while the host's available memory covers its
  realistic size and what the test VMs in use will still take as they grow to theirs, with 16 GB kept free
  for the maintainer. Realistic is what a VM holds once a run has it going: a build VM its static 6 GB, the
  Exchange VM its static 8 GB, an Outlook guest about 6 GB of its dynamic memory (it resumes at about 2.5 GB
  and held 3.9 to 5.0 GB in the runs measured). What the VMs in use hold now comes from one narrow Hyper-V
  query at the start, about 16 ms, which gives the processor budget its sizes too; a run that waits asks
  nothing. Until 2026-12-15 only a pool's second and third members were checked, at their startup memory -
  12 GB for an Outlook guest - against the memory free at that moment, so runs that looked at once all
  saw the same free memory.
- **Where a run starts.** `host/Invoke-TestsOnBuildVm.ps1` looks at the gate on every turn of its queue
  before it touches a build VM - before its place in the queue, a lease or a lock;
  `host/Invoke-LiveTierOnGuest.ps1` before its build and on every turn of its wait for a guest, the
  same way; `host/New-TestbedClone.ps1 -Execute` before it takes the source. A turn the gate holds back
  keeps the run's ticket in the testbed's queue (`host/TestbedPool.ps1`), so the runs start in the
  order they came when it opens. A run that
  takes a VM decides it under the gate's claim and writes its start there, so two runs never both
  start on the same reading. The janitor and the idle-saver are not gated: they put VMs away.
- **A waiting run holds nothing and says so**: what it waits for, and since when, once a minute in its
  own output, and in `gate\waiting\<pid>.json`, which `Set-TestbedPause.ps1` lists. It waits up to
  its own limit - `-QueueTimeoutMinutes`, `-LeaseWaitMinutes` - and then ends as INFRA, not tested.
  The first look at the load takes 30 s. Between looks a run sleeps until a file of the testbed's
  state changes - the switch turned off wakes every waiting run at once - or 30 s pass, and then reads
  the load from its own readings, without waiting a window out again.
  `summary.txt`'s time line gives the build runner's wait at the gate as `gate`.
- **Nothing runs in the background for it**: no task, no service, no sampling process, so no window
  can open. A run measures in its own process while it waits.

**Deliberate failure directions**, each chosen so the wrong answer is visible rather than silent:

- **An unreadable or expired lease does not protect the VM.** Treating a corrupt lease as live
  would let one truncated write pin a VM awake for ever. Getting it wrong this way saves a VM
  someone was using, which is immediately visible and fixed by resuming.
- **A lease whose holder died stops protecting when it expires.** That is why leases are short
  and renewed rather than long. Do not take an eight-hour lease to avoid renewing.
- **The saver refuses loudly when it cannot see Hyper-V.** It checks before the loop, because
  the per-VM "not on this host" skip swallows a permissions failure exactly as it swallows an
  absent VM - and an unelevated run would then skip every VM, print nothing, exit 0, and look
  like a machine where nothing was ever idle. That is not hypothetical; it is what the first
  version of this did.
- **The task only ever saves.** It never starts, stops, checkpoints or deletes a VM.
- **The gate's pause file, when it cannot be read, holds runs back; the load, when it cannot be read,
  does not.** A switch half-written must not let runs in, and it says which file to delete; a broken
  measurement must not stop every agent's testing, and the run says it went without the limit.

**One trap this cost, recorded so nobody repeats it.** The lease expiry is compared as a Unix
second count, not as `expiresUtc`. PowerShell's `ConvertFrom-Json` silently coerces an ISO-8601
string into a `DateTime` of Kind `Unspecified`; re-parsing that object's rendering drops the UTC
marker, and `ToUniversalTime()` then treats a UTC instant as local and shifts it by the offset.
Measured here: every lease read as having expired two hours before it was written, so the saver
would have suspended VMs that were in active use. A number cannot be coerced into anything but
a number.

## 6. What is still unknown

A runbook that implies completeness it does not have is worse than one that names its holes.
These are the holes. Each is a **question a rebuilder must answer for themselves**, not a step
that was left out.

**The original guest, `OutlookAI-TestVM`, was retired and deleted on 2026-10-03** (Q105 (a)). What
an item below still marks unknown "for the original guest" can no longer be read off it, so it
stays unknown for good; it is kept because the published measurements were taken on that machine
(§3).

**Things only the maintainer can answer, because only the VM knows them**

1. **Hyper-V generation, Secure Boot, TPM, vCPU, RAM, disk size, checkpoint type.**
   `host/New-TestbedVm.ps1` picks defaults and says loudly that it is picking them; it is not a
   record of the original.
2. **Defender exclusions, and everything about the ORIGINAL guest's Windows.** An indexer, a
   400 MB PST and real-time AV interact, and nobody has recorded whether an exclusion is in
   place. Note what changed here and what did not: for guests built from
   `guest/autounattend.template.xml` the edition, the ISO, the licensing stance, the computer
   name, the locale and the time zone are all decided in that file and are therefore a record.
   For the guest the published measurements were actually taken on, they remain unknown, and no
   answer file written afterwards can turn that into knowledge.
   **Reconciled with `MEDIA.md` 2026-09-27 - some of this IS recorded for the original guest.**
   `MEDIA.md`'s first version (`7cceb1d`, 2026-08-24) recorded it as Windows 11 Enterprise LTSC
   Evaluation, build 26100, a `TIMEBASED_EVAL` install with a 90-day clock, and its licence-clocks
   section measured that clock on the guest the same day: about 82 days left. The build number
   dropped out when the Windows section was rewritten for the staged image that afternoon
   (`9a627fa`); a dated note there puts it back. Its number format was Dutch: the remediation
   console printed `4.000` for four thousand on it (`78dcb6f`, the same day, when it was the only
   VM; `MEDIA.md` tells that story without naming the machine). **Still unknown for the original
   guest:** the ISO it was installed from - `MEDIA.md`'s first version found no Windows media on the
   host at all - its computer name, the rest of its locale, its time zone and its power policy.
   Defender exclusions are open on every guest: no build script adds one, and none has been read
   off a guest. `testbed.json`'s `unrecorded` list asks the same about the same machine, and is
   narrowed to match.
3. **Office version, channel, bitness and install method**, and how the first-run wizard is
   suppressed. Bitness in particular: the test host is x64 because the `Search.CollatorDSO`
   provider needs an x64 host, but whether Office itself must be x64 is untested.
   **Reconciled with `MEDIA.md` 2026-09-27 - most of this IS recorded, for the original guest
   too.** `MEDIA.md`'s Office section says it was installed with the Office Deployment Tool from
   `Workstation.xml`, the maintainer's own configuration: `ProPlus2024Volume`, channel
   `PerpetualVL2024`, `OfficeClientEdition="64"` - the settings recorded 2026-08-24 and the file
   named 2026-09-15, as how it was built, not read off the guest. On that guest it MEASURED the
   licence SKU `Office24ProPlus2024VL_KMS_Client_AE`, `VOLUME_KMSCLIENT` (its licence-clocks
   section, 2026-09-15), and its version-gap table, measured the same day, gives a guest build of
   16.0.17932.20884 on `PerpetualVL2024` (which guest that table read it does not say). The
   script-built guests are installed from `Testbed.xml`: the same settings without Visio, Project
   and proofing tools, with the installer's UI off and updates pinned. **Still open:** how the
   original guest's first-run dialogs were suppressed - the script-built ones use
   `guest/Set-OfficeFirstRunSuppressed.ps1` (§1 step 4b) - and whether Office must be x64: every
   guest is 64-bit by configuration, and a 32-bit Office has never been tried. `testbed.json`'s
   `unrecorded` list asks the same question about the same machine, and is narrowed to match.
4. **The second Windows account.** The layout in `Docs/live-tier-on-the-vm.md` §1.1 needs two
   Windows accounts, one indexed and one not. The guest has `vmadmin`. Whether a second account
   exists, what it is called, and whether it has its own clone and runtime, is unknown.
   **SUPERSEDED 2026-09-15 (noted 2026-09-27):** there are two GUESTS instead, one account each,
   `vmadmin` - index state is a property of the machine, not of an account
   (`Docs/live-tier-on-the-vm.md` §1.1a; §2.4 is marked NOT NEEDED). No second account is built.
   The original guest's accounts beyond `vmadmin` were unrecorded until 2026-10-03, when the
   gitignored credential file kept for one, `vm-credentials-vmindex.json`, was read: a second
   account, `vmindex`, created 2026-08-24 to host the INDEXED corpus store (`testbed.json`'s
   `unrecorded` list has the detail). What, if anything, was built under it is recorded nowhere,
   and with that guest deleted it never will be.
5. **Which Outlook profile is default, and how the switch is automated.** Two profiles are known
   to exist, `Outlook` and `OutlookAITest`. The switch is a registry value under
   `HKCU\...\Outlook` and Outlook must not be running when it changes - but the exact value and
   whether anything automates it is unrecorded.
   **ANSWERED 2026-09-16/17, and the first answer was wrong.** `guest/Set-DefaultOutlookProfile.ps1`
   was written to do this through `IProfAdmin::SetDefaultProfile`. The first time it was ever run it
   threw `E_NOINTERFACE` on `IID_IProfAdmin` (Office LTSC 2024, 16.0.17932.20884) - `MAPIInitialize`
   and `MAPIAdminProfiles` both succeeded, only the QueryInterface failed, and the cause has not been
   established (**it has since: the interop's wrong IID, not Office - established 2026-09-24, §4b**).
   The script now writes the documented `HKCU\...\Outlook\DefaultProfile` REG_SZ and
   refuses a profile that does not exist; that route is **measured working** on the same guest the
   same day. It matters more than it looks: the corpus tool LOGS ON with the default profile rather
   than attaching to whatever Outlook is running, so the wrong default makes a corpus build refuse.
   Still unrecorded: which profile the ORIGINAL guest had as default.
6. **Whether the three-store layout exists at all.** Everything measured so far was taken against
   ONE PST named `Outlook Data File`. Corpus B, the bystander store, the hub named after the
   dummy address, and the dummy account itself are a design in a document; no evidence in this
   repository shows any of them has been built.
   **BUILT since, on the script-built guests (noted 2026-09-27)** - the runbook says which
   checkpoint holds what: the dummy POP3 account and the hub named after it, `tier@vm.invalid`,
   its own delivery store; the identity account's own store, `identity@vm.invalid`, minted on
   both guests per Q87 (runbook §4.1b, §4.2b); a bystander, `bystander@vm.invalid`, on
   `OutlookAI-Unindexed` (§4.1 step 6, §4.1a); and a 20,000-item corpus on each guest (§3).
   `OutlookAI-Unindexed`'s tier profile was read over COM on 2026-09-24: exactly three stores
   (§4.1 step 8). Still unknown for the original guest.
7. **Whether the mail sink is installed**, which build, and on which ports.
   **ANSWERED for both script-built guests, 2026-09-24 (noted 2026-09-27):** Inbucket 3.1.1
   (`MEDIA.md`), installed by `guest/Install-MailSink.ps1` on loopback - SMTP 25, POP3 110 and the
   web UI's 9000 - and `-Verify` reported `SINK-READY` on `OutlookAI-Unindexed` (`CP-08-MAIL-SINK`)
   and `OutlookAI-Indexed` (`CP-13-MAIL-SINK`, again `CP-13C-MAIL-SINK` on 2026-09-27): runbook
   §2.7, §4.1 step 3, §4.2 step 3, §4.2b step 4.3. Still unknown for the original guest.
8. **The PST file paths of every store except the corpus one.** The corpus store's path is
   recorded in `testbed.json` because the manifest header carried it; nothing records the others.
   **Recorded since for the script-built guests (noted 2026-09-27):** `OutlookAI-Unindexed`'s
   tier profile, read on 2026-09-24, has the hub at `C:\OutlookAI-Tier\Outlook.pst`, the bystander
   at `C:\OutlookAI-Tier\bystander.pst` and the identity store then at `identity.pst`
   (`testbed.json`'s `_readOffTheGuest`; runbook §4.1 step 6); the minted identity store since Q87
   is `C:\OutlookAI-Tier\Outlook Data File - IdentityMint.pst` (§4.1b), the same file name on
   `OutlookAI-Indexed` (§4.2b). Still unrecorded for the original guest.

**Things nobody has answered yet, which a rebuilder will hit**

9. ~~**Does one Windows account's Outlook profile really stay out of the index while another's is
   in it?**~~ - **NO LONGER LOAD-BEARING** (two guests now, `Docs/live-tier-on-the-vm.md` §1.1a),
   and the half of it that still matters is **MEASURED, 2026-09-16**: the crawl scope manager on a
   real Windows 11 machine carries exactly one Outlook rule, `mapi16://{SID}/`, under
   `HKLM\SOFTWARE\Microsoft\Windows Search\CrawlScopeManager\Windows\SystemIndex\WorkingSetRules`,
   with `Include=1` and `Default=0` - a **user** rule, one URL per Windows account. Above it sits a
   documented Group Policy, `PreventIndexingOutlook`, which outranks any user rule and is what makes
   an exclusion durable. **And one thing the runbook says is wrong**: `Docs/live-tier-on-the-vm.md`
   §1.1 justifies "one switch per account" by claiming there is no per-store URL, and there is -
   Microsoft documents excluding a single store through the Crawl Scope Manager with
   `mapi16://{SID}/StoreDisplayName($Hash)/`. The conclusion holds for the **dialog**, which offers
   one tick and cannot even display the difference; the reason given for it does not. What was
   still open was whether Outlook re-creates its rule on the next start. **ANSWERED 2026-09-24
   (Q69), on a guest that IS indexed:** Outlook writes its own rule - a root and a user INCLUDE
   rule - but only when it runs NOT elevated, which no Outlook on these guests ever had (runbook
   section 8 item 22). **And an exclusion written through the API holds against it**: a non-elevated Outlook started on top of an excluded scope left it excluded (five minutes, three runs), and the rows crawled before the exclusion were purged by the indexer itself within 4.5 minutes - provided nothing restarted the service first: a restart one second after the rule, or the old policy-rule-restart order, left all 20,048 rows in place through a reboot. The policy on its own is not a crawl-scope rule at all - the service still reports the scope in - although on a guest that was never indexed it does stop a non-elevated Outlook registering itself (six minutes, no rule, no row), so `OutlookAI-Unindexed`'s recorded state - the policy only - holds against either kind of Outlook as it stands. `guest/Set-OutlookIndexingDisabled.ps1` writes the
   rule through the Crawl Scope Manager API - the rule is what excludes - and the policy beside it as a
   second layer on Outlook's side, and its `-Verify` asks the service whether the scope is in or out, and why. The 2026-09-16 background, every claim labelled by source, is in
   `.work/unindexed-guest.md`.
10. ~~**Does Outlook accept `@` in a store display name?**~~ - **ANSWERED: YES, MEASURED TWICE,
    2026-09-15, Office LTSC 2024 16.0.17932.** The hub store must be named after the dummy
    account's SMTP address because several tests use the display name as an address, and this
    gated the whole draft family. Nothing in Microsoft's documentation or in any community source
    states a character restriction either way, so it could only ever be settled empirically - and
    it was, twice, by two different routes, neither of them the probe written for it:
    - through a **`.prf` import** - the profile Outlook built from `guest/tier-profile.prf` carries
      a store whose `Store.DisplayName` reads back **over COM** as literally `tier@vm.invalid`;
    - through a **root-folder rename** - `guest/Rename-OutlookStore.ps1` renamed a store from
      `Outlook Data File` to `tier@vm.invalid` and `Store.DisplayName` followed, without breaking
      the account's delivery-store binding.

    The `@` is accepted, stored, and read back unchanged through both. `Docs/live-tier-on-the-vm.md`
    §8 item 2 carries the same answer with the full evidence.
    **`Add-OutlookPstStore.ps1 -NameProbe` has been REMOVED** rather than left pointing at a
    settled question - and it could not have survived anyway, because it created and deleted a
    throwaway profile, and **deleting a profile has no free route** now that `IProfAdmin` is gone.
    That missing capability is recorded in `guest/OutlookMapiInterop.ps1`'s banner rather than
    quietly dropped; nothing in the build needs it.
11. ~~**Does smtp4dev actually serve POP3?**~~ - **ANSWERED 2026-09-15: YES, and pin 3.15.0.**
    **SUPERSEDED 2026-09-24 (Q71, noted 2026-09-27): the sink is Inbucket 3.1.1, not smtp4dev**
    (`Docs/live-tier-on-the-vm.md` §1.4, §2.7 has the three-way comparison; `MEDIA.md`). Everything
    below about smtp4dev is the record of a road not taken: its four corrections are moot, and two
    of its conclusions do not carry over. The password is settled differently - Inbucket accepts
    any password or none (measured), but Outlook itself prompts before connecting, so a password is
    stored by `guest/New-TierProfile.ps1 -StoreSinkPassword`. And Inbucket DOES consult the user
    name: a POP3 login reads only the mailbox its `USER` names, so an account's POP3 user must be its
    lowercase local part (§2.7, "the mailbox rule").
    The doubt was well-founded and the conclusion is the other way. Issue #155, "Support
    retrieval of messages using POP3", really was closed **as not planned** - in 2022. POP3 then
    shipped **three years later** from an unrelated pull request (#1888, merged 2025-10-03) with
    no issue behind it, and first appears in a stable release at **3.11.0** (2025-12-06);
    `Server/Pop3/Pop3Server.cs` is absent at 3.10.3 and present at 3.11.0. **Pin 3.15.0**, not
    3.11.0: 3.14.0 added the ability to disable POP3/IMAP by a null port, and 3.15.0 added a POP3
    `NOOP` handler. So the documented sink design **is** buildable - but POP3 here is an
    eleven-month-old, single-PR feature with one end-to-end test, and reading its source found
    two RFC 1939 violations (`TOP` advertised in `CAPA` and not implemented; `DELE` deleting
    immediately and **renumbering the mailbox mid-session**, so `DELE 1; DELE 2` deletes the
    wrong item). `guest/Install-MailSink.ps1` asserts both rather than assuming either way.

    **Four corrections fall out of this and are not yet made**, because which of them survives
    depends on a decision that is the maintainer's - a sink is a third media precondition and
    `MEDIA.md` names two, so `.work/mail-sink.md` §8 frames it rather than acting on it.
    `Docs/live-tier-on-the-vm.md` §2.7 names the winget package `RnwoodLtd.smtp4dev`; **the id is
    `Rnwood.Smtp4dev`**, so that command cannot work. Its configuration keys all live under a
    **`ServerOptions`** root object, and a key written at the file root is read by nothing. A port
    of **`0` means auto-assign**, not disabled - only `null` disables a listener. And its TLS
    settings are incomplete: **`Pop3TlsMode` is a separate key**, documented in the source as
    independent of the global `TlsMode`, so setting only the latter leaves POP3 advertising
    `STLS` to a client the PRF configured for no encryption.

    **One new collision, which nothing had recorded.** smtp4dev's POP3 checks credentials against
    nothing, but its `PASS` handler **refuses an empty password** - while
    `guest/tier-profile-forcepst.prf` deliberately carries no password key at all. POP3 has no
    anonymous mode, and on an unattended guest a credential prompt is a hang rather than a
    prompt. The likely answer is a one-time manual entry with *Remember password*, preserved by
    the checkpoint, exactly as the accounts themselves are - but §2.8 does not say so.

    **And it settles §8 item 3 of the runbook:** with `AuthenticationRequired: false`, POP3
    **never consults the username** and always serves the auto-created catch-all mailbox. No
    mailbox needs provisioning for the account name.

    Full evidence, with a source per claim and an explicit list of what could not be
    established - including whether Outlook issues `TOP` at all - is in `.work/mail-sink.md`,
    which is gitignored scratch: move it under `Docs/research/` if it should outlive the session
    that produced it. **IMAP is not a fallback**: an IMAP account gets its own store,
    `Account.DeliveryStore` is read-only, and Microsoft documents "deliver to an existing Outlook
    Data File" only for POP accounts - so the hub-PST arrival assertion is unsatisfiable with one.
12. **How the built server exe reaches the path the tier-3 tests expect.** The path is baked into
    the test assembly at build time as `AssemblyMetadata("McpServerExePath")` and points into the
    repository's `bin` tree - but the guest cannot build, so nothing puts a binary there.
    `host/Publish-GuestPayload.ps1` stages `C:\OutlookAI-Q5\server\`, which is where the recovered
    guest scripts point, and that is *not* the same path. Running tier 3 on the guest needs this
    resolved.
    **ANSWERED 2026-09-24, by construction (noted 2026-09-27):** the guest builds the suite itself
    now (§2's correction), and the Release build bakes `McpServerExePath` =
    `C:\OutlookAI-Q5\src\McpServer\OutlookAI.McpServer\bin\Release\net10.0-windows\OutlookAI.McpServer.exe`,
    a file that exists (`Docs/live-tier-on-the-vm.md` §4.1 step 7; again §4.2 step 6, §4.2b
    step 4.6).
13. **Whether the live suite has ever run on the guest at all.** `Docs/live-tier-on-the-vm.md` §9
    says nobody has run the `Portable` subset end to end anywhere. Everything measured on the VM
    so far was driven by `guest/Invoke-GuestMeasure.ps1` talking raw stdio to the server, not by
    `dotnet test` - which the guest cannot run, having no SDK.
    **Half answered (noted 2026-09-27):** both guests have the SDK and the suite - `TEST-READY`,
    3,105 tests discovered and 17 run, offline, on each (runbook §4.1c, §4.2b step 4.6) - but the
    LIVE tier has still not run on any guest (runbook §4.1 step 9, §8 item 22).
    **When it does, read one result first (Q74 C3, 2026-10-03):**
    `LiveDecodeVerifyTests.ShortDecodedId_OpensAsTheItemItself_OnAPstStore` asserts an INFERENCE - that
    the 24-byte id decoded from an index URL opens on a PST, as the item itself, because on a PST those
    bytes are the entry id (`McpServer/OutlookAI.Core/Mapi/EntryIdCodec.cs`, runbook §8 item 24). No run
    has tried it. A pass confirms it; a failure is a finding about PSTs to record before anything is
    changed, not a test to loosen. It runs on the indexed guest only (`Requires=SearchIndex`).

**Things nobody can put in a repository**

14. A Windows licence and an Office licence.
15. A host with Hyper-V and enough disk for a guest plus a ~400 MB PST plus checkpoints.
16. The guest account password (§4).

---

## 7. Keeping this honest

`Tools/Checks/check-testbed-references.ps1` runs before every release (`Tools/Publish-Release.ps1`),
beside the other three guards and under both shells, and by hand from any checkout. It fails
when:

* a tracked document references a repository path that does not exist and is not on its declared
  list of intentionally-absent paths;
* an intentionally-absent path stops being gitignored (which would mean the next commit could
  publish it);
* the corpus parameters stop agreeing across `testbed.json`, `guest/Build-Corpus.ps1` and
  `Docs/corpus-measurement-plan.md`;
* a script in this directory is not named by the table in §5, or the table names one that does
  not exist;
* a script in this directory fails to parse;
* something credential-shaped appears in a tracked file under `Testbed/`;
* the answer-file template stops holding placeholders where the password belongs, or a filled
  `autounattend.xml` becomes tracked;
* the live-test settings template stops holding tokens only, or its fields stop matching
  `live-test-settings.example.json`'s, or a guest section of `testbed.json` or the synthetic
  guest's values in `live-test-settings.synthetic.json` name different ones, or the renderer's
  guest destination stops agreeing with where `host/Publish-LiveTierPayload.ps1` builds the suite,
  or any file called `live-test-settings.json` becomes tracked, or an address-shaped value in
  `live-test-settings.example.json` or `live-test-settings.synthetic.json` stops ending in
  `.invalid` (Q79, 2026-09-24: this repository is public, and an address that can resolve is one
  somebody could own).

The last two are not paranoia. The value they look for has been committed to this repository
before, and an unattend password is `<Password><Value>...</Value></Password>` - which does not
read as an assignment, so the credential-shaped check would walk straight past it.

**And one about the scripts themselves (check 9, 2026-09-24).** It fails when a script under
`guest/` that writes - the registry, the mailbox through any Outlook COM session, a scheduled task,
a service, a locale or power setting, or a process launch - does not call the `vmadmin` guard, or
calls it only after its first write. It was written the day three such scripts were found, one of
them renaming stores behind a banner that claimed an identity check it did not have. The four
writers it found unguarded outside that change are declared in the check by name, each with its
reason, and that list can only shrink (§4b).
