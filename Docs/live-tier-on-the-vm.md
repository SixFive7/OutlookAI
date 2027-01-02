# The live-tier test VM: building it from nothing, and running it

**Who this is for.** Someone rebuilding this machine after it has been deleted, corrupted or
moved to another host, with nothing but this repository and a Windows ISO. It assumes no
knowledge of how the tier grew up. It is also the reference for running the tier once the
machine exists.

**Read `AGENTS.md`'s Mailbox Safety section first.** Nothing here overrides it. Every rule in
it applies on a test machine too, and the guards described below are what enforce it.

**Secrets are not in this repository, which is public.** Guest account passwords, the host's
scratch paths and anything else that identifies a real machine live in the maintainer's own
notes. Where this document needs one it says which secret, never the value.

---

## 1. What this machine is, and why it is shaped that way

Four shape decisions drive everything below, and three of them are counter-intuitive enough
that they get their reasons here rather than in passing.

### 1.1 Two GUESTS, because one Outlook profile cannot split the index

Half the live tier needs an indexed store and the other half needs an unindexed one. Two data files in
one Outlook profile with one of them left out of the index is the obvious arrangement, and it is not one
a person can set. Windows Search takes Outlook in by a MAPI scope of **one URL per Windows user account**,
`mapi16://{SID}/`, which covers that account's whole Outlook profile, and the Indexing Options dialog has
one switch for it. A rule for a single store does exist - `mapi16://{SID}/StoreDisplayName($Hash)/`, which
Microsoft documents through `ISearchCrawlScopeManager::AddUserScopeRule` - but the dialog can neither set
nor show one: its "Microsoft Outlook" is the same name for every excluded `mapi` URL.

So the split is per **machine**: `OutlookAI-Indexed` holds `Corpus A` and is indexed, `OutlookAI-Unindexed`
holds `Corpus B` and is not (the id table is in `Testbed/README.md` section 3). Each has **one** Windows
account, the `vmadmin` its answer file creates, and one copy of the toolchain. Section 2.4 sets the index
state of a guest and proves it.

> **WHO WRITES THE RULE, AND WHETHER AN EXCLUSION LASTS - MEASURED 2026-09-24 (Q69).** Outlook
> writes it itself - a search root and a user INCLUDE rule for `mapi16://{SID}/`, within seconds of
> starting - but **only when it runs NOT elevated**: an elevated Outlook never touches Windows
> Search, which is why neither guest ever had the rule (section 8 item 22). The testbed now writes
> the same rule, value for value, through the Crawl Scope Manager API
> (`Set-OutlookIndexingDisabled.ps1 -Enable -Execute`). **A user EXCLUDE rule written through the API
> holds**: in three runs a non-elevated
> Outlook - the one that registers the scope - ran five minutes on top of it and left it excluded,
> nothing queued and no row back, and it held through the reboots after. **The policy alone is not
> an exclusion the service knows about**: with only `PreventIndexingOutlook = 1` the service still
> reports the scope IN and purges nothing - which is why the rule is now the exclusion and the
> policy the second layer. On a guest that was never indexed the policy alone does stop a
> non-elevated Outlook registering itself - six minutes, nothing added - but it cannot undo a scope
> something else included. And rows crawled BEFORE an exclusion go only if the service
> is left alone while it purges them: a restart in that window loses the purge - every row was still
> there after a reboot (section 2.4, the Q69 block, item 3).

### 1.1a Index state is a property of the MACHINE, not of an account

Until 2026-09-15 the design was one machine with two Windows accounts, one indexed and one not, and it
rested on something nobody had measured: that Windows Search keeps one account's scope out while it takes
another's in. The two guests do not need that to be true. It was not disproved; the build just stopped
depending on it. **If the two guests are ever folded into one machine again, measure that first.**

**Two OUTLOOK PROFILES per guest are still required** - that is 1.2, and it is a different
constraint entirely: the corpus generator refuses any profile holding a mail account, so corpus
work and tier work cannot share one profile even on a machine with a single logon.

### 1.2 Two OUTLOOK PROFILES, because the corpus generator refuses an account

`corpus-build` refuses any profile that has **a mail account at all**, with no override flag.
That refusal is deliberate and it is not a nicety: the generator creates unsent items in bulk,
and the first real run put 5,532 of them into the target store's Outbox, inert only because
that profile could not send. On a profile with an account those would have been 5,532 real
messages queued for delivery.

So corpus work happens in a profile with **no accounts**, and the tier runs in a profile that
has the dummy account. Switching between them is a restart of Outlook, and it recurs: every
corpus rebuild is another switch.

### 1.3 The stores, the two lists, and what every store holds

**Rewritten 2026-09-24** for two decisions the maintainer made that day (Q70): the generator now
builds a small, tagged **population** into the hub and the bystander (and the identity store), and
the one list that used to mean two things is **split into a watched list and an indexed list**.
Everything below describes that final shape.

| Store | Named | Watched | Indexed list | What is in it |
| --- | --- | --- | --- | --- |
| Hub | as its account's address, e.g. `tier@vm.invalid` | yes | **first**, on the indexed guest | the **hub population** (56 items - generator v2 with its 12 undated items switched off, Q98 (a) 2026-10-03; section 3b) plus whatever a run is writing |
| Bystander | as an address, e.g. `bystander@vm.invalid` | yes, and a **declared bystander** | **second**, on the indexed guest | the **bystander population** (300 items - its 42 undated items switched off, Q98 (a); section 3b) - never written by a test. It has **no Inbox and no Sent Items**, on purpose (below) |
| Corpus A / Corpus B | anything - `Corpus A` in the examples | yes, and a **declared bystander** | **last**, on the indexed guest | the measurement corpus: at least **160,000** items on the indexed guest (`minimumItemCount` in `Testbed/testbed.json`) - **built there at 160,000 on 2026-10-03, as `Corpus A`, mounted in both profiles (section 4.2d)**; no minimum is recorded for the unindexed guest's |

These three are the floor, and the shape of the committed example (section 2.8b says why the table
stays there). **Section 2.8b adds a fourth store, the identity account's**: named as its address, e.g.
`identity@vm.invalid`; watched and **not** a declared bystander, which is the point of it; **not** in
the indexed list; holding the **identity population** (8 items, section 3b) plus the identity tests'
transient drafts.

**The indexed list is empty on the unindexed guest** - the exclusion is per machine (section 1.1a),
so every store there is unindexed, hub and bystander included. That is intended and costs nothing,
because the tests that need an index run on the other guest; a rebuilder should not read an empty
`index.perStore[]` row there as a fault.

#### The two lists (split 2026-09-24)

`expectedStoreDisplayNames` used to mean two things at once, and a machine could only be described
truthfully while the two happened to coincide. They are now two lists:

* **`expectedStoreDisplayNames` - the WATCHED list.** Every store the tier profile mounts. It is
  what the count tripwire censuses (with the bystander and delegate lists unioned in), what the
  identity-draft grant is drawn from, what `list_accounts` exactness counts, what `outlook_health`'s
  reachability check reads, and what the archive-resolution test walks.
* **`indexedStoreDisplayNames` - the INDEXED list.** The stores the index-tier tests measure, in
  order; each must be discoverable in the search index with mail in it. **Absent, it means exactly
  the watched list** - which is what every index test read before the split, so a settings file
  written earlier behaves as it did. Present, it may name only watched stores, never a delegate
  mailbox, and must include the hub; empty is allowed only on a Portable machine, and there every
  index test **refuses** rather than iterate nothing (`LiveTestSettings.RequireIndexedStores`).

The identity store is the reason the split had to happen: it is watched, written to and granted,
and holds almost nothing - one list could not say "watch it, but do not demand an index scope of it".
The admission check (`TripwireWatchSoundness`) does not read the indexed list at all.
`T1/StoreListSplitTests` pins both the loader rules and, from the compiled IL, which consumer reads
which list.

**The ORDER of the indexed list is read.** Several index tests read its first entry - the post-filter,
the filter shapes, the sender filter - so the hub, whose population carries attachments, unread mail
and senders, comes first. The exclude-subfolders measurement takes the first non-hub entry and needs a
mail folder with populated children, which only the bystander population has - so the bystander comes
second and the corpus last. `Testbed/host/New-LiveTestSettings.ps1` refuses any other order.

**Every indexed store except the corpus is named as an `.invalid` address.** Not tidiness: the product
finds a small store in the index only through mail addressed to it (`TryDiscoverStoreScopeByAddress`)
where it has no list of the index's stores, and tries that only for a name shaped like an address
(`MailService.EnsureCatalogCoverageFromCom`). A 300-item bystander named `OutlookAI
Bystander` beside a 160,000-item corpus is missed by the 2000-row discovery sample, and health then
reports it missing from the index. The corpus dominates that sample and may keep a plain name. Every
population item is addressed to or sent from its store's owner for the same reason.

#### The bystander

The tripwire **exempts the hub**, because the hub is where the suite writes; a machine whose only
store is the hub gets a guard that censuses, reports zero failures, and is structurally incapable of
reporting anything else - and the tier refuses to start on it (`NO STORE THIS CENSUS WATCHES CAN
PRODUCE A FAILURE`). The bystander must therefore be a store **no test ever touches**, and it must hold
a few hundred items rather than none, because an empty store exercises the item-by-item identity path
over nothing. A corpus is the wrong shape for that: the identity budget is 5,000 items per folder and
25,000 per store (500 and 3,000 until `QUESTIONS.md` Q9 (b), 2026-12-21), and each of the four
folders of the 160,000-item corpus holds more than 5,000, so that corpus falls back to bare counts.

**It is populated by the generator** (`corpus-build --population bystander`, section 3b) - 300 dated
items in four mail folders, every one inside the identity budget, two of them subfolders of the one
the "Inbox" items go into. (Generator v2 also defines 42 undated appointments, contacts and tasks for it;
they are switched off since 2026-10-03 - Q98 (a), section 3b.) The
earlier objection that "the generator tags everything it creates, and the bystander's whole job is to
be untouched" does not hold: the tag is the CORPUS tag, which no artifact sweep can select, and no test
writes to the store either way.

**And it keeps the shape it was chosen for: no arrival folders.** The bystander is also the
absent-arrival-folders store (Q5): a PST attached with `AddStoreEx` has Deleted Items and none of
Inbox, Sent Items, Drafts, Junk Email, Calendar, Contacts or Tasks - measured on `OutlookAI-Unindexed`,
2026-09-24 - and nothing is to give it any. The generator used to ask Outlook for them anyway: it
CREATED Drafts and Junk Email in it, and for its Inbox got the PST's hidden root, where 172 items then
sat out of sight (section 4.1, step 6). Since generator v2 no lookup creates a folder, and a folder the
store lacks is replaced by a visible **stand-in** under the store's root - `OutlookAI-Corpus-Folder-6`
for the Inbox items and its two subfolders, `-5` for Sent Items, and `-9`/`-10`/`-13` (typed Calendar,
Contacts and Tasks folders) for the undated kinds while those are switched on, which since 2026-10-03
they are not - recorded in the manifest, so teardown removes it.
None is a default folder, so the store still has no arrival folders. Whether any TEST needed the
bystander's Inbox was checked, test by test, before deciding to keep this shape: section 3b.

#### What each list refuses, and what it does not (corrected 2026-09-24, Q77)

This section used to say that a bystander named in only one of `expectedStoreDisplayNames` and
`bystanderStoreDisplayNames` refuses the tier. **The code does not do that, and on the maintainer's
decision the documents now say what the code does:**

* **`bystanderStoreDisplayNames` is what DECLARES a bystander.** It denies the store every kind of
  write and keeps it in the census - the census watches every declared bystander **whether or not
  `expectedStoreDisplayNames` names it**, deliberately, so the declaration alone is sufficient
  (`T1/TripwireBystanderStoreTests.TheCensusWatchesEveryDeclaredBystanderEvenOneNoOtherListNames`).
* **A store in `expectedStoreDisplayNames` and not declared is inside the identity-draft grant.** That
  is the identity account's legitimate shape (section 2.8b), not a mistake. The tier refuses it only in
  the one case that matters: when no watched store is left that is both non-hub and denied every
  write, because then the census can fail on nothing.
* **On a test guest, name every mounted store in `expectedStoreDisplayNames` as well** - declared
  bystanders included. The tier would not refuse the omission, but `outlook_health`'s reachability
  check and `list_accounts` exactness read only that list, and a store missing from it is one they
  never look for. The renderer holds guests to this; the maintainer's own file is not held to it.

**A corpus store is a declared bystander wherever the tier mounts it.** It is a store no test may write to, which is exactly
what the declaration means. Before that was true, the identity tests resolved to `Corpus A` and drafted
**into the measurement corpus**.

**`Corpus B` is deliberately declared in NO settings file.** It lives on the unindexed guest, in the corpus
profile only, and a declared bystander the running profile does not mount is censused, not found, and
refuses the tier.

### 1.4 A dummy account AND a loopback sink - decided 2026-09-24, reversing 2026-09-15

**DECISION (2026-09-24): the testbed guests get a mail sink - Inbucket 3.1.1 on `127.0.0.1`,
started with the guest.** The maintainer's direction is that every live test moves to the guests
**without compromising on the tests**, and that the guests stay deterministic, reproducible and
rebuildable from scratch. Thirteen live methods put mail on the wire (section 1.4a). Twelve could
have been rewritten to seed items into the PST instead - but that is a change to the tests - and
the thirteenth, the product's own two-step `send`, cannot be replaced at all. A sink runs all
thirteen as written. Asked to build one, the maintainer asked instead for "a simple ready made
open source tool... as simple as possible"; section 2.7 says why that is Inbucket, and
`Testbed/MEDIA.md` records it as the one third-party program on the guests, under a carve-out of
`AGENTS.md`'s Dependencies rule that the maintainer confirmed.

**What the 2026-09-15 decision weighed, and what answers each point now:**

| Declined on 2026-09-15 because | Answered on 2026-09-24 by |
| --- | --- |
| A sink is a third media precondition, which the Dependencies rule forbids | the maintainer's carve-out for this one tool. It is media in `Testbed/MEDIA.md`: fetched on the host by `Testbed/host/Get-TestbedMedia.ps1`, pinned by a hash its maintainers publish, never fetched on a guest |
| smtp4dev's POP3 refuses an empty password and the `.prf` carries none, so somebody types one per guest | Inbucket's POP3 accepts any password, **including none** [SOURCE]. Outlook prompts before it connects, so `guest/New-TierProfile.ps1 -StoreSinkPassword` stores one (section 2.7) |
| smtp4dev deletes at `DELE` and renumbers the mailbox mid-session, and advertises `TOP` without implementing it | Inbucket deletes at `QUIT`, keeps message numbers fixed and implements `TOP` [SOURCE]; `Testbed/guest/Install-MailSink.ps1 -Verify` asserts each one on the guest |
| a sink buys exactly one method nothing else covers | still true, and no longer the question: the decision is not to rewrite the other twelve |

`[SOURCE]` means read in Inbucket's source at tag `v3.1.1`.

**What this gives back.** The Outbox is a canary on the guests again. With delivery really
happening, mail that stays in the Outbox is a send-path fault, so `LiveMailSink.EnsureOutboxDrained`
and the zero-artifact sweep over folder 4 mean on a guest what they already meant on the
maintainer's machine. The no-sink decision had made that guard vacuous there; this undoes it.

**What it costs, stated plainly.** One third-party program on the guests, never in the product; a
SYSTEM scheduled task that starts it at boot; three loopback listeners (`25`, `110`, and the web
UI's `9000`, which cannot be switched off); and a POP3 password stored in the profile, because Outlook
prompts for one before it ever connects (measured, section 2.7).

**It runs on both guests.** `-Verify` reported `SINK-READY` on `OutlookAI-Unindexed` on 2026-09-24
(section 2.7, `CP-08-MAIL-SINK`) and on `OutlookAI-Indexed` the same day and again on 2026-09-27
(section 4.2 step 3, section 4.2b step 4.3). So the `[SOURCE]` rows of the table above that `-Verify`
asserts - any password or none accepted, deletes applied at `QUIT`, numbers fixed, `TOP` implemented -
are measured on both guests. The RFC deviations section 2.7 lists are still read from source.

### 1.4a Why the account points at `127.0.0.1`

The account exists because `NewDraft` resolves an `Account` object by SMTP address and refuses
when none matches, which is what puts the entire draft, update/discard, HTML-draft and send
families out of reach of an account-less machine.

Pointing it at an unroutable server was the first plan and it is wrong. A send **queues** and
never leaves, the Outbox is in the mandatory zero-artifact sweep, and so every run that sent
anything would fail its own teardown forever on residue nothing could remove.

**"Six live methods also need the mail to genuinely arrive" - CORRECTED 2026-09-15, it is 13, and
the error was mechanical.** Six *files* hold an arrival wait; `T2/LiveInboxArrival.cs` says so in
its own header, describing the five verbatim copies it replaced "and a SIXTH copy [that] was
missed". A file count was read as a method count, and three further arrival waits were never in
that consolidation at all - `LiveFreshModeTests`' own loop, `LiveSweepScopeTests`' 240 s loop, and
the T3 stdio pollers. **13 methods put mail on the wire and all 13 depend on it arriving.**

**And the number that actually matters is 1.** Of 127 live methods, exactly one needs the wire in
a way nothing else can substitute: `T3/Phase5LiveMcpToolShapeTests.SendTool_TwoStepFlow_RoundTrip_-
OverRealStdio_WithAuditLines`, which is the only test that calls the product's own `send` tool with
a valid token and lets Outlook submit. The other 12 need an item to *appear in the Inbox with a
known subject*, which direct PST creation already produces - the corpus generator builds 20,000
such items, and `LiveOutlookTestMailer.SaveTaggedDraftWithAttachments` already made exactly this
trade for exactly this reason, noting that **drafts are indexed exactly like received mail**.

**`Requires=Transport` over-declares by 12**: 25 methods carry it, 13 use it.

**So the account is configured for a local sink that delivers back, and since 2026-09-24 the
guests have one.** It points at `127.0.0.1` on `25` and `110`, which is exactly where
`Testbed/guest/Install-MailSink.ps1` binds Inbucket, and the tier profile needs no change of
server, port or encryption for it (section 2.7 lists what it must say). All 13 methods that put
mail on the wire run on a guest as written, and section 4's VM filter - which already selects
them - becomes correct rather than a list of tests that could only fail.

**Until a guest's sink is installed and its `-Verify` reports `SINK-READY`, do not send on that
guest.** A send with nothing listening queues in the Outbox, and the tier's Outbox check then
refuses every later run until that item is removed - through the suite's own helpers, never from a
shell (`AGENTS.md`, mailbox-safety rule 1).

**`OutlookAI-Unindexed` reports `SINK-READY` since 2026-09-24**, the first guest to - installed,
restarted and verified again, starting with the guest (section 2.7). **`SINK-READY` is not the whole of
it:** Outlook must also be able to LOG IN to the sink, and with no stored POP3 password it does not - it
prompts before it ever connects (measured, section 2.7). A guest's accounts therefore also need
`Testbed/guest/New-TierProfile.ps1 -StoreSinkPassword -Execute` before a run that sends.

---

## 2. Building the machine from nothing

**The steps, in order and with every line to type, are `Testbed/README.md` section 1.** This section is what stands
behind them: what each part is, why it is so, and what was measured. Section 2.11 says what today's checkpoints
hold and which step makes it.

### 2.1 The hypervisor and the guest

* Hyper-V guests, named `OutlookAI-Indexed` and `OutlookAI-Unindexed`; the build VM, which has no
  Outlook, is `OutlookAI-Build` (`Testbed/README.md` section 1c). Every host script takes the name
  explicitly and none defaults to one (`Testbed/README.md` section 4a). `OutlookAI-TestVM` was the
  original, hand-built guest - retired and deleted on 2026-10-03 (Q105 (a)) - and stays in
  `Testbed/testbed.json` only as the provenance of the published measurements: do not build under
  that name. Both Outlook guests, read from Hyper-V on 2026-12-28: generation 2, Secure Boot and a
  virtual TPM on, 6 virtual processors, 12 GB of startup memory with dynamic memory on, a 128 GB
  disk, Standard checkpoints, and no network switch.
* Windows 11. The edition, image and locale the guests are built to **are** recorded, in
  `Testbed/MEDIA.md`; the exact build of whatever you install is still
  yours to record beside the VM. **An Outlook build difference is the first thing to suspect when
  a live test behaves differently here than on the maintainer's machine** - and that is not
  hypothetical. Measured 2026-09-15: the guest's Office is **3,598 builds ahead** of the
  maintainer's - 16.0.**17932**.20884 (`ProPlus2024Volume`, `PerpetualVL2024`) against
  16.0.**14334**.20848 (`ProPlusSPLA2021Volume`, `Production::LTSC2021`). That gap is deliberate
  and accepted; it is a known limit, recorded in section 9 and in `Testbed/MEDIA.md`.
* **Networking should be Internal, Private or disconnected.** The sink binds to loopback and
  nothing on this machine needs to reach the internet after the toolchain is installed. A test
  VM with a mail server on it and a route to the outside is an open relay waiting to happen.
* **Auto-logon, no lock screen, no sleep.** Outlook never finishes starting in session 0, so
  anything driving it must run in an interactive session. Reached over PowerShell Direct that
  means a scheduled task registered with `-LogonType Interactive`, never a direct remote call.
  A guest that sleeps mid-build loses a twelve-minute corpus run.
* The guest shell is **Windows PowerShell 5.1**. No `??`, no ternary, no `-p` on `mkdir`.
* Set the guest's **time zone and locale deliberately and write them down**. Outlook parses
  DASL date literals in the MACHINE locale, and a day-first literal on a Dutch-locale box
  silently returns the wrong rows. The corpus tool formats its own literals year-first for
  exactly this reason, but nothing protects a query typed by hand.

**Checkpoint `CP-01-WIN-CLEAN` - with BOTH discs ejected first, then delete the answer ISO.** Use
`Testbed/host/New-TestbedVm.ps1 -Name <vm> -CompleteInstall -Execute`, which waits for first logon to
finish, ejects the Windows ISO and the answer disc, takes the checkpoint, confirms it holds no disc,
and only then deletes the answer ISO. The order matters because the answer ISO carries the guest
password in clear text, and a checkpoint taken with the disc still attached references the file: it
then cannot be deleted without breaking that checkpoint's restore. Measured 2026-09-24 - both current
guests' `CP-01-WIN-CLEAN` reference their answer ISO, which is why those two ISOs are kept until the
from-scratch rebuild replaces the guests (see `Testbed/README.md` section 1b).

### 2.2 Office

* **Classic Outlook, desktop.** The "new Outlook" has no MAPI and no `Outlook.Application`, so
  the entire suite dies the moment the machine is migrated to it. The configuration leaves it out.
* **From the disc image `Testbed/host/Get-TestbedMedia.ps1` makes, with the configuration on it**
  (`Testbed/MEDIA.md`, "Installing Office on a guest"): `Testbed/media/office-ltsc2024.xml`,
  `ProPlus2024Volume` on `PerpetualVL2024`, 64-bit, 16.0.17932.20884, with no product key. 64-bit because the
  `Search.CollatorDSO` OLE DB provider the index tier reads needs an x64 host; whether Office itself has to be
  64-bit is untested - a 32-bit one has never been tried.
* Suppress the first-run wizard and the "add an account" prompt:
  `Testbed/guest/Set-OfficeFirstRunSuppressed.ps1` (`Testbed/README.md` section 1). A profile
  that opens a dialog cannot be driven over COM, and the suite cannot answer one.
* Updates are off in the configuration (`<Updates Enabled="FALSE" />`). An Office auto-update would
  invalidate the Office checkpoint silently.

**Checkpoint `CP-02-OFFICE-INSTALLED`, before Outlook has ever started**: its first start makes the tier
profile, and the first start of any Office program begins Office's 30 days (`Testbed/MEDIA.md`, "The licence clocks").

### 2.3 Toolchain, repository and add-in

The guests have no git, no clone and no network: everything below arrives staged from the host.

* **.NET SDK 11.0.100, win-x64, installed from STAGED media** by `Testbed/guest/Install-DotnetSdk.ps1`
  (`Testbed/MEDIA.md` declares the precondition). Nothing pins a feature band - there is no
  `global.json` in this repository. 11.0.100 is what the host runs, and the host publishes the
  payload the guest measures with: one toolchain across both is one fewer difference to suspect.
  **x64 is not optional** (`PlatformTarget x64`, and `Search.CollatorDSO` has no 32-bit story here).
* **`net48` needs no separate install.** `OutlookAI.Core` carries `Microsoft.NETFramework.ReferenceAssemblies`,
  so the reference assemblies travel in the offline package feed. The tests project targets
  `net11.0-windows` only, so a `dotnet test` run never builds the `net48` target at all.
* **No git and no clone.** The source arrives as a `git archive` of a NAMED COMMIT, and every
  NuGet package in the restore closure arrives as an offline folder feed - both staged by
  `Testbed/host/Publish-LiveTierPayload.ps1`, which re-restores the whole suite against that feed
  **on the host** first, so a feed short of one transitive package fails in seconds here rather
  than after a slow copy-in there. An archive rather than the working tree, so no stale `obj/`
  travels across carrying the host's package paths.
* Build once so the server exe exists where the tier-3 tests look for it. That path is baked
  into the test assembly at build time as `AssemblyMetadata("McpServerExePath")` and points at
  `McpServer\OutlookAI.McpServer\bin\<Config>\net11.0-windows\OutlookAI.McpServer.exe`.
  A guest builds the suite itself, so that path is right by construction: a guest that builds it
  bakes a path into its own tree where its own build just put the exe. The staged
  `C:\OutlookAI-Q5\server\` payload stays what it is, and the two no longer have to be the same
  path.
* **The add-in, on BOTH guests, built from a named commit - a scripted build step since
  2026-09-24, in two halves since 2026-10-03** (`Testbed/README.md` section 1, steps 5b and 7c). This
  line used to say "install the add-in and let it run once", and the script-built guests never had
  it: nothing in the build installed it.

**Which tests need it, and exactly what they read.** Two, both through
`McpServer/OutlookAI.Core/Services/HealthReporting.cs` (`ReadTuningState`), over
`HKCU\Software\OutlookAI\Tuning`, with the value names of `McpServer/OutlookAI.Core/AddIn/AddInServerContract.cs`:

| Test | Declares | Asserts | Reads |
| --- | --- | --- | --- |
| `T3/Phase7LiveMcpToolShapeTests.Health_OverStdio_OnThisMachine_HasOutlookVersionAndTuning` | `AddInRegistry` | `tuning.managed` is true | `Initialized`, a nonzero **REG_DWORD** |
| `T2/LiveHealthTests.Health_OnThisMachine_ReportsOkWithFullDetail` | `SearchIndex`, `MultipleStores` and, since 2026-10-08, `AddInRegistry`, which it needs | `Tuning.Managed`, `Tuning.Enabled`, `Tuning.LastReconcileUtc` not null | `Initialized` and `Enabled` as nonzero **REG_DWORD**s, `LastReconcileUtc` as a **REG_SZ** |

**The type matters as much as the value**: `HealthReporting`'s `AsBool` accepts a boxed `int` and
nothing else, so a REG_QWORD 1 reads as not-managed. The third test that declares `AddInRegistry`,
`T2/LiveUiSearchBackendTests.FlippingUserHiveValue_DrivesAdviceAndHealthField_BothStates`, writes the
value it tests itself and does not need the add-in. **Both guests need it** because the Phase-7 test
declares nothing that keeps it off the unindexed one - and there it asserts
`index.wSearchStartMode == "automatic"`, which `Testbed/guest/Set-OutlookIndexingDisabled.ps1`
deliberately keeps true.

**Why a build from a commit, not a released installer.** The add-in and the server agree about those
values through one file both are built with. The suite on a guest is built from a named commit
(`Testbed/host/Publish-LiveTierPayload.ps1`); pairing it with the last release's add-in would test a
contract nobody changed together. So `Testbed/host/Publish-AddInPayload.ps1` builds the add-in from a
commit too, and records the hashes of the two contract files; the guest compares them with the
suite's and reports a mismatch as `BROKEN`. A pinned release installer remains the fallback for a rebuilder with
no Visual Studio - it is what users get, and it is exactly the drift this avoids.

**A plain build of the add-in REGISTERS it on the machine that builds it**, and on the maintainer's
workstation that repoints his own Outlook at a build output. Read in the VSTO build targets: every
build runs `RegisterOfficeAddin`, which rewrites `HKCU\Software\Microsoft\Office\Outlook\Addins\OutlookAI`,
and `SetInclusionListEntry`, which writes a VSTO trust entry. The workstation already carries such
trust entries for builds made under this repository's agent worktrees. The host script builds with
three guards - the registration target off the chain, the writing tasks replaced by logging
stand-ins, and a before/after snapshot of the host that fails on any trace - and three runs left the
workstation identical. Its banner is the record. Since Q81 (2026-09-27) `OutlookAI.csproj` itself
stops both writers outside Visual Studio; the script keeps its guards, because it can build a commit
from before that change.

**On the guest, `Testbed/guest/Install-OutlookAIAddIn.ps1`, in TWO PHASES at TWO RUN LEVELS, both through the
interactive task** - decided by the maintainer 2026-10-03 (Q100, option 3):

    .\Register-InteractiveTask.ps1 -Script "& 'C:\OutlookAI-Q5\Install-OutlookAIAddIn.ps1' -Phase Install -Execute"
    .\Register-InteractiveTask.ps1 -RunLevel Limited -Script "& 'C:\OutlookAI-Q5\Install-OutlookAIAddIn.ps1' -Phase FirstRun -Execute"

Until then one `-Execute` did all six steps below from the elevated task, so the Outlook of step 5
started elevated - and an elevated Outlook never feeds Windows Search (section 8 item 22), which
broke the indexed guest's rule that every Outlook there starts unelevated. Now `-Phase Install`
(elevated, the task's default `RunLevel Highest`) does steps 1 to 4 and records what it installed and
when, never starts Outlook, and ends `INSTALLED-NEVER-RAN` (exit 2) by design; `-Phase FirstRun`
(`-RunLevel Limited`) does steps 5 and 6 and installs and writes nothing. Each refuses the other's
token, and `-Execute` without `-Phase` is refused. `ADDIN-READY` means what it meant - the state the
tests read, written by THIS start - and only FirstRun reaches it; `-Verify` compares the state with
the install record, so a state older than the last `-Phase Install` reads `INSTALLED-NEVER-RAN`.

1. **The VSTO runtime** from staged media (`Testbed/MEDIA.md`), because `Installer.iss` installs
   prerequisites only when it is NOT silent - and an unattended guest can only run it silently.
2. **The product's own installer**, `/VERYSILENT`: per-user, `|vstolocal` registration, the
   slow-add-in exemption, the signing certificate into the user's TrustedPublisher store - exactly
   what a user gets.
3. **Trust, written rather than clicked.** A self-signed certificate in TrustedPublisher does not
   retire the ClickOnce trust prompt, and on an unattended guest a prompt is a hang - the hand-built
   guest's `CP-05-ADDIN-TRUSTED` was somebody clicking through it. The script writes the inclusion
   entry the prompt itself writes: `HKCU\Software\Microsoft\VSTO\Security\Inclusion\<guid>` with
   `Url` and `PublicKey`. Microsoft Learn says accepting the prompt creates an entry holding a URL
   and a public key, and Microsoft's Japan Office support blog gives its registry path and value
   names; the maintainer's workstation holds an entry of exactly that shape for this installer's own
   install path; and the runtime's own IL stores and compares entries that way - by URI, and by key
   blob. The key is read out of the installed deployment manifest and must match the installed
   certificate and the payload.
4. **`VSTO_LOGALERTS=1`**, so a load failure writes `<app>\OutlookAI.vsto.log` instead of
   vanishing.
5. **Outlook started once, NOT elevated** (FirstRun), over COM, headless, in a watchdogged child
   job - never quit, never killed. Before it, a preflight: installed, registered, trusted, the
   payload's build, the runtime present and not hard-disabled - or it stops with Outlook untouched,
   because without the trust entry the start would put the trust prompt on the console. While the
   job still holds Outlook it reads the started OUTLOOK.EXE's token, as
   `Start-OutlookUnelevated.ps1` does, and an elevated one is `BROKEN`.
6. **Proof, not exit codes**: `LastReconcileUtc` written AFTER that start, `Initialized` and
   `Enabled` of the right type, `LoadBehavior` still 3, nothing in Outlook's disabled list, the
   add-in connected and answering a call into it, no window left on screen by the run, and the
   installed build the payload's. Until 2026-12-15 also no Claude Code registration question pending,
   which would have surfaced as a modal dialog mid-tier; the add-in asks none since Q250 and Q252.

**It does not disturb the index exclusion or the corpora.** The add-in's tuning service
(`Services/OutlookTuningService.cs`) writes only under HKCU - Outlook's Search key (four search-box
preferences), the Cached Mode user and policy keys (Exchange sync settings), and the PST key (a
larger file-size cap). `Set-OutlookIndexingDisabled.ps1` writes only HKLM - the Windows Search
`PreventIndexingOutlook` policy and the crawl-scope rule. The two sets are disjoint, none of the four
search values decides whether a store is indexed, and nothing in the add-in's startup path touches
an item or a store. That is read from both sources; the guest script also snapshots the exclusion
state before and after its Outlook start and says if anything moved. **The order, since the
split: the install before step 7b**, so 7b's own `-Verify` certifies the exclusion with the add-in
present, and **the first run after it** (step 7c): its Outlook is NOT elevated, and a non-elevated
Outlook adds itself to the index within a minute of starting, so on the unindexed guest the
exclusion must already be there. Then `Set-OutlookIndexingDisabled.ps1 -Verify` on either guest.

**It ran on both guests as one phase first, and printed `ADDIN-READY`** -
`OutlookAI-Unindexed` on 2026-09-24 (section 4.1 step 4, `CP-09-ADDIN-READY`), `OutlookAI-Indexed`
the same day and again on 2026-09-27 (section 4.2 step 4, section 4.2b step 4.4): `NOT-INSTALLED`
first, then `ADDIN-READY` twice each time, the trust entry kept on the second run, and the index
exclusion state unchanged by it.

**The two phases RAN on a guest - `OutlookAI-Unindexed`, 2026-10-03 - and work as designed. Their
first run found a PRODUCT DEFECT: in a NOT elevated Outlook the add-in's tuning reconcile never
finishes, so on a fresh guest step 7c ends `BROKEN`, not `ADDIN-READY` (below). Fixed the same day (Q128,
the last record of this section): the same proof from `CP-08` now ends `ADDIN-READY` with no registry
step.**
Until that day their proof was the host's: `-SelfTest`, 168 assertions under Windows PowerShell 5.1
and PowerShell 7 - seven reading the script's own syntax tree - eleven rules broken on purpose in
scratch copies, each caught, and the four `Tools/Checks` guards.

*The run.* The guest restored to `CP-08-MAIL-SINK` - the checkpoint before `CP-09-ADDIN-READY`: no
add-in, no VSTO `v4R`, the tier profile the default with its POP3 password stored, the Q80 policy in,
the index excluded by the POLICY alone (that line predates the scope rule), Outlook not running. The
payload built on the host from `27161ae` by `Testbed/host/Publish-AddInPayload.ps1` (guard 3
`UNCHANGED` over 305 host lines), staged with the pinned `vstor_redist.exe` and `27161ae`'s guest
scripts. Every phase through `Register-InteractiveTask.ps1` in session 1 and every plain `-Verify`
over PowerShell Direct, while a READ-ONLY poller in session 0 sampled OUTLOOK.EXE every 0.5 s: its token
(TokenElevation, TokenElevationType, integrity level), command line, parent and modules. Raw logs,
one file per step below, the poller and both build-VM runs: `.work\q100-proof\` in the main checkout.

| # | What ran | Verdict, exit code, and what else was seen |
| --- | --- | --- |
| 1 | `-SelfTest` (guest), `-Verify` | 138 assertions, 0 failures (the contract section SKIPs off the repository); `NOT-INSTALLED`, 3 - `v4R` absent, `v4` 10.0.60910 |
| 2 | `-Execute` with no `-Phase`, default task | refused, 1: `REFUSING: -Execute needs -Phase since 2026-10-03 (Q100)`, both phase commands printed; nothing installed, no record |
| 3 | `-Phase Install -Execute`, default task (elevated) | **`INSTALLED-NEVER-RAN`, 2**, 66 s: the runtime installed (`v4R` 10.0.60917, 35 s), the installer 14 s, the trust entry and `install-addin-record.json` written, the exclusion state `UNCHANGED`. **No OUTLOOK.EXE at any sample, and none after** |
| 4 | `-Verify` | `INSTALLED-NEVER-RAN`, 2 - "the add-in has NOT run since" |
| 5 | `-Phase FirstRun -Execute` from the DEFAULT task; `-Phase Install -Execute` at `-RunLevel Limited` | both refused, 1, in under 4 s - `REFUSING TO RUN -Phase FirstRun: this session is ELEVATED` and `REFUSING TO RUN -Phase Install: this session is NOT elevated` - no Outlook, the record untouched |
| 6 | `-Phase FirstRun -Execute`, `-RunLevel Limited` | **`BROKEN`, 1**, 253 s. COM start 3.5 s, MAPI ok; `OUTLOOK.EXE pid 9064: token NOT elevated`; `Connect = True`, the add-in answered `GetRestartNeeded()`; `Initialized` and `Enabled` written - and **no `LastReconcileUtc` in 240 s**. Exclusion `UNCHANGED`. Outlook left running headless; it had closed by itself 3.5 minutes later |
| 7 | `-Verify -WithOutlook` at Limited, then `-Verify` | `INSTALLED-NEVER-RAN`, 2, both - Outlook had closed, so the COM half was not checked. **Wrong: the add-in had run.** Fixed in the script (below) |
| 8 | the fixed script: `-SelfTest`, `-Verify`, then FirstRun again | 151, 0 failures; `BROKEN`, 1 - "the add-in HAS run since ... registration reconcile wrote ...Mcp\LastReconcileUtc at 16:01:25Z ... Tuning\Applied records 4 of the 13 Desired values"; FirstRun `BROKEN`, 1: "tuning state (Tuning\LastReconcileUtc) written NEVER, in 240 s; registration reconcile (Mcp\LastReconcileUtc) written after 2.4 s" |
| 9 | **Control:** the five Cached Mode policy values written from session 0, elevated, equal to `Tuning\Desired` - as a GPO would set them | - |
| 10 | `-Phase FirstRun -Execute`, Limited | **`ADDIN-READY`, 0**, 8.4 s: COM 2 s, `LastReconcileUtc` 2.1 s in, `tuning walk: ... 13 of the 13`, `token NOT elevated`, `GetRestartNeeded() = True`, exclusion `UNCHANGED` |
| 11 | `-Verify` | `ADDIN-READY`, 0 - "the add-in has run since" |
| 12 | `-Phase Install -Execute` again, default task | **`INSTALLED-NEVER-RAN`, 2, over that valid state**, 12 s: "already registered: v4R 10.0.60917 - not reinstalling", "kept the existing entry ... same URL, same key", the record rewritten; no OUTLOOK.EXE |
| 13 | `-Verify`; FirstRun, Limited | `INSTALLED-NEVER-RAN`, 2 - "LastReconcileUtc '...16:20:11Z' is from before" the install at 16:20:55Z; then `ADDIN-READY`, 0, 5.7 s, `GetRestartNeeded() = False` |
| 14 | `Testbed/host/Restart-Guest.ps1 -Execute`, then `Set-OutlookIndexingDisabled.ps1 -Verify` | restarted in 22 s (Outlook had closed by itself); **`UNINDEXED`**: two readings 10 minutes apart, `mapiRows=0 outlookRowsTotal=0`, the catalog `IDLE` with 430 other items - after three NOT elevated Outlook starts, with the policy-only caveat that line carries |
| 15 | `Restore-VMSnapshot CP-13B-LIVE-GREEN`, saved, lease released | no checkpoint kept from this run |

*That the add-in loaded in the NOT elevated Outlook, independently of the script.* For each of the four
FirstRun starts the poller read OUTLOOK.EXE as `TokenElevation=0 TokenElevationType=3` (Limited) at
integrity `0x2000` (Medium), command line `OUTLOOK.EXE -Embedding`, parent `svchost.exe -k DcomLaunch` -
started by COM, not by the task - with `VSTOLoader.dll` and `vstoee.dll` mapped into it within 0.8 s.
`Addins\OutlookAI\LoadBehavior` stayed 3 after every run (Outlook sets 2 on a load that fails), and
Outlook's own `...\16.0\Outlook\AddInLoadTimes` gained an `OutlookAI` value at the first start and then
recorded loads of 829 ms and 625 ms. `OutlookAI.dll` itself never appeared in the module list; a
managed assembly need not.

*The defect, read on the guest and in the source.* `OutlookTuningService.Reconcile` walks its catalog
in order: four `search.*` values in Outlook's user Search key, then D25's five `caching.policy.*`
values under `HKCU\Software\Policies\Microsoft\Office\16.0\Outlook\Cached Mode`, then two user Cached
Mode values and two PST size values, and `LastReconcileUtc` last. `HKCU\Software\Policies` grants the
user ReadKey only - Administrators and SYSTEM hold FullControl, and a filtered token does not use the
Administrators group (its ACL read on the guest; the maintainer's workstation's has the same shape).
So in a NOT elevated Outlook the first policy write throws, the reconcile's catch-all swallows it to
the debugger, and nothing after it runs: `Tuning\Applied` held the four search values and nothing
else, the policy key and the user Cached Mode key were absent, and the reconcile's own bookkeeping -
updating `RestartNeeded`, writing `PolicyConflicts` and `LastReconcileUtc` - never ran. The class's own summary says "Everything is
HKCU - no elevation is ever required"; for the Policies hive that is not so. **What hid it:** the
single elevated `-Execute` this split replaced - its Outlook could write there, and every later
start, elevated or not, found the five values in sync. Both live guests were installed by that
`-Execute`, so they should carry the five values too - not read on them in this run. **What it means for users:** the installer is
per-user and Outlook runs NOT elevated, so on any machine where an administrator, a GPO or an earlier
elevated Outlook has not already set those five values, the reconcile never completes - the user
Cached Mode and OST size values never apply either, and `outlook_health` reports
`tuning.lastReconcileUtc` null. The maintainer's workstation carries the five values and a fresh
`LastReconcileUtc` (read 2026-10-03), so it is not affected; who set them there is not recorded.
**The control (step 9) isolates it:** the same build, guest, token level and command, and only the
five values differ - `BROKEN` without them, `ADDIN-READY` with them. It is a control, not a build
step: setting them in the testbed would hide the defect exactly as the elevated `-Execute` did.

*The script, fixed from this run (step 8).* `-Verify` judged "run since the install" by the tuning
state alone. It now also reads the add-in's second startup marker, `Mcp\LastReconcileUtc` - written by
the registration reconcile at every start, failed or not - and an add-in that started since the
install without finishing a tuning reconcile is `BROKEN`, with when it started and how far its walk
got (`Tuning\Applied` against `Tuning\Desired`, printed as `tuning walk`). FirstRun watches that marker
during its wait, so a tuning state that never comes says which failure it was, and its timing is no
longer read after the 240 s wait (step 6 printed "registration reconcile after 245.4s"). `-SelfTest`:
187 assertions, 0 failures, on the build VM under Windows PowerShell 5.1, with all 21 scripts'
self-tests passing (`Testbed/host/Invoke-TestsOnBuildVm.ps1 b2cbee7 -SkipSuite`); 151 on the guest,
whose copy has no repository for the contract section.

**Not settled by it:** `ADDIN-READY` on a fresh guest, which waited on the defect - settled by the Q128 run
below; the indexed guest -
that an unelevated first run there feeds the index and leaves it `INDEXED`; `-Verify -WithOutlook`
against a running Outlook, which had closed each time before the attach was tried; and the two live
tests on a guest installed this way.

**The defect, fixed (Q128), and the proof again from `CP-08` - `OutlookAI-Unindexed`, 2026-10-03.**
Decided by the maintainer the same day (Q128): *"Allow reading it and changing it from the gui. If
the change requires admin and the user is not admin generate a uac prompt."* What changed:

* **The reconcile never stops early** (`Services/TuningReconciler.cs`, split out of
  `OutlookTuningService` so the test project can pin it - T1 `TuningReconcilerTests`). A value Windows
  refuses to write for lack of rights is skipped and listed in `Tuning\NeedsAdministrator` - a REG_SZ
  of `;`-joined entry ids, `Services/AddInServerContract.cs` - which `outlook_health` reports as
  `tuning.needsAdministrator`; every other value is still applied; any other failed write is skipped
  too; and the bookkeeping - `RestartNeeded`, `PolicyConflicts`, `NeedsAdministrator`, then
  `LastReconcileUtc` - is written in a `finally`, each write on its own.
* **OutlookAI Settings shows the five policy values**, one row each: current, desired (a list - the
  choice is stored at once as the desired value), and whether it is in effect or needs an
  administrator. **Apply as administrator** starts `OutlookAI.PolicyWriter.exe` through ShellExecuteEx
  `runas` - one UAC prompt for every value that needs it.
* **The helper** (`PolicyWriter/`) is the one program in the product that runs elevated, and a
  privilege boundary: it accepts `--sid <SID> --office <major>` and some of the five value names with
  the values the dialog offers (`Services/CachedModePolicy.cs`, `Services/PolicyWriterRequest.cs`),
  refuses anything else whole before writing, refuses unless the SID is the user of the process that
  started it - read from the session manager, in the helper's own session - and writes
  `HKEY_USERS\<SID>\Software\Policies\Microsoft\Office\<major>\Outlook\Cached Mode`, never HKCU: a
  standard user who approves the prompt with an ADMINISTRATOR's credentials gets a helper running as
  that administrator, whose HKCU is the administrator's hive. It never loads a hive. It is built by the
  add-in's own build (a ProjectReference), listed with its SHA-256 in the signed
  `OutlookAI.dll.manifest`, flattened beside `OutlookAI.dll` and installed to `{app}` by the
  installer's `publish\*` rule; `requireAdministrator` in its manifest, so it cannot run with a
  filtered token at all.

*The run.* `CP-08-MAIL-SINK` restored and started; the payload built on the host from `efb9c91` by
`Testbed/host/Publish-AddInPayload.ps1` (guard 3 `UNCHANGED` over 305 host lines, no build warning;
`publish\OutlookAI.PolicyWriter.exe` 26,624 bytes, SHA-256 `AEC67A1B...`, a `<file>` with that hash in
the signed manifest) and staged with the pinned `vstor_redist.exe` and `efb9c91`'s guest scripts. Every
phase through `Register-InteractiveTask.ps1` in session 1; in session 0, read-only, a poller sampled
OUTLOOK.EXE every 0.5 s and a WMI process-start trace recorded every `OutlookAI.PolicyWriter.exe` and
`consent.exe` with its PARENT process id. Raw logs, one file per step, the harness and the build-VM
runs: `.work\q128-proof\` in the main checkout (the second pass in `second-pass\`).

| # | What ran | Verdict, exit code, and what else was seen |
| --- | --- | --- |
| 1 | `-SelfTest` (guest), `-Verify` | 158 assertions, 0 failures (the contract section SKIPs off the repository); `NOT-INSTALLED`, 3 |
| 2 | `-Phase Install -Execute`, default task (elevated) | **`INSTALLED-NEVER-RAN`, 2**, 99.6 s: `v4R` 10.0.60917 installed, the installer, the trust entry and the record written; no OUTLOOK.EXE at any sample |
| 3 | `-Phase FirstRun -Execute`, `-RunLevel Limited` | **`ADDIN-READY`, 0**, 16.6 s, **with no registry step of any kind**: COM 6.4 s, `LastReconcileUtc` 7.2 s after the start, `token NOT elevated`, `Connect = True`, `GetRestartNeeded() = True`, `tuning walk: 8 of the 13`, and the note *"the add-in skipped 5 value(s) it may not write without an administrator, and finished its reconcile"* - `Tuning\NeedsAdministrator` = the five `caching.policy.*` ids; the policy key absent; the user Cached Mode values 0/0 and the PST values 102400/96256 written; exclusion `UNCHANGED` |
| 4 | OutlookAI Settings, opened through the add-in's automation hook (`OpenSettings`) and read with UI Automation, Limited | the five rows: current `(not set)`, desired `All (0)`, `Not used (0)`, `On (1)` three times, state `Needs administrator`; **Apply as administrator...** enabled. (A second Outlook start meanwhile: its startup reconcile wrote nothing, cleared `RestartNeeded`, and listed the five again) |
| 5 | the helper, `CreateProcess` from a Limited task, a valid request | did not start: *"The requested operation requires elevation"*; nothing written |
| 6 | the helper from the elevated task: 14 requests it must refuse | 12 refused **exit 2** (arguments): none at all, a sixth name, a name in other case, `SyncWindowSetting=2`, `DownloadSharedFolders=2`, `0x0`, `--office 18.0`, `--hive HKLM`, a value twice, no `--sid`, `S-1-5-18`, `<SID>_Classes`; 2 refused **exit 3** (user): this machine's built-in Administrator (`...-500`) and `S-1-5-21-1-2-3-4` - *"the process that started this helper runs as ...-1000"*. Afterwards the policy key in no loaded hive under `HKEY_USERS` |
| 7 | the helper elevated, valid: `SyncWindowSetting=0 SyncWindowSettingDays=0` for vmadmin's SID | **exit 0**, *"WRITTEN under HKEY_USERS\S-1-5-21-...-1000\Software\Policies\Microsoft\Office\16.0\Outlook\Cached Mode"*; of every loaded hive under `HKEY_USERS` only that one holds the key, both values REG_DWORD |
| 8 | **Apply as administrator...** pressed (UI Automation), the UAC prompt ended from session 0 by `Stop-Process` | *"Windows did not start the administrator helper: Unknown error (0xffffffff) (-1)."* ShellExecuteEx hands back the consent process's own exit code, and `Stop-Process` ends it with -1 - not what a user's No does. Nothing changed |
| 9 | the same, the prompt ended with `ERROR_CANCELLED` (1223) - the code `consent.exe` ends with on No | **"Cancelled at the administrator prompt. Nothing was changed."**, 3.5 s after the press, in the dialog's secondary colour, not as an error; no helper started; the three values still `Needs administrator` |
| 10 | the same with `ConsentPromptBehaviorAdmin` 0 ("elevate without prompting") for the step, 5 restored after | **"The values were written to your Outlook policy settings. Restart Outlook for them to take effect."** 0.6 s after the press, and the restart line. The trace: **`OutlookAI.PolicyWriter.exe` started with parent `OUTLOOK.EXE -Embedding`** - AppInfo makes the requester the elevated process's parent, which the helper's user check relies on. All five rows `In effect`, the button disabled, `NeedsAdministrator` empty, `Applied` 13 of 13 |
| 11 | `-Phase FirstRun -Execute` again, Limited | **`ADDIN-READY`, 0**, 8 s: `LastReconcileUtc` 2.4 s in, `tuning walk: 13 of the 13`, `needsAdministrator=` empty, `GetRestartNeeded() = False`, token NOT elevated, exclusion `UNCHANGED`; `-Verify` `ADDIN-READY`, 0 |
| 12 | a probe: one byte appended to `{app}\OutlookAI.PolicyWriter.exe`, then FirstRun | `ADDIN-READY`, `Connect = True`: **the VSTO runtime does not check that file's manifest hash when it loads the add-in** - the signed manifest records the helper, it does not guard it on disk |
| 13 | `Restore-VMSnapshot CP-13B-LIVE-GREEN`, saved, lease released | no checkpoint kept from this run |
| 14 | a second pass from `CP-08`, the same payload: `-Phase Install`, then FirstRun at Limited | `INSTALLED-NEVER-RAN`, 2, in 115.6 s; then `ADDIN-READY`, 0, in 14.4 s, the five listed again |
| 15 | in OutlookAI Settings, **12 months** chosen in `SyncWindowSetting`'s list - by the list's own `CB_SETCURSEL` and the `CBN_SELCHANGE` a pick sends - then **Apply as administrator...**, prompt-free consent | the row read desired `12 months (12)`, still `Needs administrator` (the reconcile tried and was refused); then *"The values were written..."* in 1.3 s, all five `In effect`, `SyncWindowSetting` 12 in the registry, the helper's parent `OUTLOOK.EXE` again |
| 16 | **All** chosen again, Apply as administrator | that row alone `Needs administrator`, then written: `SyncWindowSetting` 0, all five `In effect`; restored to `CP-13B-LIVE-GREEN`, saved, lease released |

**Not settled by it:** a standard user approving the prompt with ANOTHER account's credentials - every
guest has one account, so step 10's requester and helper were the same user; the helper's check and
its `HKEY_USERS\<SID>` target are what make that case right, pinned by T1 `PolicyWriterRunTests`, not
measured. (That question, Q142, went with the helper: see the note below.) The prompt itself was never clicked: steps 8 to 10 and 15 to 16 stood in for it from
session 0, and steps 15 and 16 chose from the list by its own messages, not by a mouse. And, as before,
the indexed guest and the two live tests on a guest installed this way.

**Superseded by Q145 (a), decided by the maintainer - no administrator, ever.** The helper,
`PolicyWriter/`, its UAC path and **Apply as administrator** are gone, and so is every write under
`HKCU\Software\Policies`: the add-in writes the Cached Mode values as the user's own settings
(`HKCU\Software\Microsoft\Office\<major>\Outlook\Cached Mode`), reads Microsoft 365 Cloud Policy and
Group Policy only to show a value an organization sets - or one an earlier OutlookAI wrote, told apart
by `Tuning\Applied` (Q151 (a)) - and leaves such a value alone (since 2026-12-31 it takes an earlier
OutlookAI's away again once Outlook has started, question 293 (b), section 4.24). So the reconcile above lists nothing in
`Tuning\NeedsAdministrator`, and the walk is 11 values, not 13. An existing account's own offline period
lives in its Outlook profile, which OutlookAI did not write then; since 2026-12-28 the settings dialog does
(`McpServer/OutlookAI.Core/AddIn/ExistingAccounts.cs`). Run on a
guest on 2026-11-18 (the next record). The record above stays as what was measured then.

**The add-in with OutlookAI.Core beside it (Q167 (a), the code-sharing refactor's first stage), against
the build before it - `OutlookAI-Unindexed`, from `CP-08`, 2026-11-18.** Two payloads, built on the host
by `Testbed/host/Publish-AddInPayload.ps1`: `8a7e902`, whose add-in references Core, and `b2fc0f7`,
master just before it, which is also the first guest run of the Q145 build. Guard 3 `UNCHANGED` over
318 host lines for both; the older commit's restore found nothing to do. For each, from a script under
the guest's lease: `CP-08-MAIL-SINK` applied over the saved guest (time synchronisation off), the
payload, its commit's `Source.zip` and guest scripts and the pinned `vstor_redist.exe` staged,
`-Phase Install` from the default task, `-Phase FirstRun` three times at `-RunLevel Limited`, and
Outlook's own `...\16.0\Outlook\AddInLoadTimes\OutlookAI` read once the last Outlook had exited. Then
`CP-16B-FROZEN-CLOCK` restored, the guest saved and the lease released. The host ran three build VMs and
the Exchange VM throughout, so every time here is a busy host's.

| Payload | Install | FirstRun, three times | `{app}` | Load times Outlook recorded |
| --- | --- | --- | --- | --- |
| `b2fc0f7` | `INSTALLED-NEVER-RAN`, 2, 85 s and 134 s in two passes | `ADDIN-READY`, 0, each time: COM start 41.3 s cold, then 3.7 s and 3.2 s; tuning walk 11 of the 11, nothing listed as needing an administrator | `OutlookAI.dll` and the two VSTO utility assemblies | 1,750 and 1,719 ms (and 1,890 in a first pass that read the value with the last Outlook still running) |
| `8a7e902` | `INSTALLED-NEVER-RAN`, 2, 146 s | `ADDIN-READY`, 0, each time: COM start 19.6 s cold, then 3.8 s and 3.9 s; the same walk | the same, and `OutlookAI.Core.dll` (1,014,272 bytes) and `System.Reflection.DispatchProxy.dll` (35,712) | 2,109 and 2,125 ms |

The add-in loads with Core's assemblies beside it and reaches `ADDIN-READY` as before. Its recorded load
times are 0.38 s longer, on one pass each in one order; the add-in uses none of Core yet, so the CLR does
not load `OutlookAI.Core.dll`, and the warm COM starts are the same. Whether the difference is the busy
host or the VSTO runtime handling two more listed assemblies is not settled by two samples; the stage
that first calls Core at startup measures it again. (A first attempt applied `CP-08` over the guest while
it still ran: it came back running but unreachable over PowerShell Direct for six minutes, and the
script now saves a running guest before applying a checkpoint.)

**The add-in calling OutlookAI.Core at startup (the code-sharing refactor's stage S3), against the build
before the refactor - `OutlookAI-Unindexed`, from `CP-16B-FROZEN-CLOCK`, 2026-11-18.** Two payloads, built
on the host by `Testbed/host/Publish-AddInPayload.ps1`: `a9d9a11`, whose add-in runs its tuning walk, its
registration decision and its reading of `~/.claude.json` through Core, and `b2fc0f7` again. Guard 3
`UNCHANGED` over 318 host lines. Four passes, alternating and `b2fc0f7` first, each from a script under the
guest's lease: the frozen checkpoint applied over the saved guest (time synchronisation off), staged as in
the record above, `-Phase Install`, `-Phase FirstRun` twice, then `~/.claude.json` written with one other
server in it and `HKCU\Software\OutlookAI\Mcp\GlobalRegistrationEnabled` set to 1, and `-Phase FirstRun`
once more. Then the frozen checkpoint restored, the guest saved and the lease released. The checkpoint
carries two load times of its own, 1,265 and 657 ms, which every pass read after its own three; the host
ran three build VMs throughout.

| Pass | Payload | Install | Three starts | Load times Outlook recorded, first start first |
| --- | --- | --- | --- | --- |
| 1 | `b2fc0f7` | `INSTALLED-NEVER-RAN`, 2, 55 s | `ADDIN-READY`, 0, each time | 5,906, 1,093 and 1,406 ms |
| 2 | `a9d9a11` | the same, 29 s | the same | 3,953, 766 and 937 ms |
| 3 | `b2fc0f7` | the same, 28 s | the same | 4,203, 750 and 688 ms |
| 4 | `a9d9a11` | the same, 54 s | the same | 4,610, 1,453 and 1,656 ms |

Every start reached `ADDIN-READY`. In every pass the registration reconcile said `claude_code_not_installed`
before the seed and `server_not_installed` after it: `a9d9a11`'s, with Core's code, read the seeded file,
found no `outlookai` entry and decided to register, and stopped where a testbed payload always stops, because
its installer carries no mail server (`Installer.iss`); the seeded file was left as it was. The first start
after an install took 3.9 to 5.9 s and the later ones 0.7 to 1.7 s with either build. The passes of one build
differ more than the two builds do, so loading Core at startup costs nothing these four passes can measure on
a busy host.

**The add-in's registration in `~/.claude.json` before and after S3 - `OutlookAI-Unindexed2`, from
`CP-16B-FROZEN-CLOCK`, 2026-11-18.** The same two payloads, one pass each, `b2fc0f7` first, under the
guest's lease: the install and one `-Phase FirstRun` as above; then, with Outlook closed, an empty file put
where the add-in looks for the mail server, `{app}\McpServer\OutlookAI.McpServer.exe` - a testbed installer
carries none, and the registration only checks that the file is there - `GlobalRegistrationEnabled` set to
1, and `~/.claude.json` written with two servers: `other`, laid out by hand with four-space indents, an
escaped `\u00e9`, `1.50` and an array on one line, and `outlookai` as an earlier version wrote it, the
installed server's absolute path and an `env` key a person added; then `-Phase FirstRun` once more.
Registration on with an entry of ours is the case the add-in rewrites without asking. With no entry at all
it asks first, and a test machine has nobody to answer: a first probe without our entry found
`awaiting_choice` with both builds, and the file untouched.

Both builds reported `healed`, wrote the portable command
`${LOCALAPPDATA}/OutlookAI/Setup/McpServer/OutlookAI.McpServer.exe`, kept the `env` key, added
`"type": "stdio"` and `"args": []`, and kept the file they replaced as `~/.claude.json.outlookai-backup`;
both results parse. `b2fc0f7` wrote the whole `mcpServers` section back on one line, `other` included, and
its `\u00e9` came back as `é`. `a9d9a11` left every byte outside the `outlookai` entry as it was and wrote
that entry on one line in its place: `{ "type": "stdio", "command": "${LOCALAPPDATA}/...", "env": {
"OUTLOOKAI_LOG": "1" }, "args": [] }`.

**The task pane on OutlookAI.Core's code (the code-sharing refactor's stage S4), driven - `OutlookAI-Unindexed`,
from `CP-16B-FROZEN-CLOCK`, 2026-11-18, run `20261118-095640-unindexed-8cf5431a1050`.** `T2/LivePaneTests`
through `host/Invoke-LiveTierOnGuest.ps1 -WithAddIn`, which installed the add-in of `4d46b49` over the
checkpoint's and reached `ADDIN-READY`. The MCP server opened a tagged draft in a compose window with one test
signature, holding a 1-pixel picture; the test typed an instruction into the pane, clicked "Edit current
draft" with `BM_CLICK`, and the pane's two requests went to the Claude CLI stand-in. Read off the open window:
the stand-in's four lines - the third one empty - became 4 paragraphs and no soft line break, as the pane has
always written them; the pane's AI then chose the second test signature, as the stand-in answered, and it
replaced the agent's (Q162 (b)); and its picture was in the document embedded, 0 of 1 left a link (D47). The
first two pane runs that day failed before this one: their add-in was the checkpoint's, which still showed
"Claude Code CLI was not found" for a CLI installed after Outlook started - which is what `-WithAddIn` and the
add-in's new re-check of the CLI are for. Not measured here: the recipients' SMTP addresses, which only an
Exchange recipient's X.500 one would change, and no PST guest has one.

**The same test beside the headless ones - 2026-11-18, eleven runs with `-WithAddIn` and the draft, signature,
headless and pane tests, from `ef70ea5` to `ea135b9`.** Every pane test from `919d116` on passed with two
requests to the stand-in, the body's and the signature choice's - for example `20261118-110304-unindexed-2973eb72c9e1`
(`OutlookAI-Unindexed2`, from `CP-16B-FROZEN-CLOCK`) and `20261118-110304-indexed-2973eb72c9e1` (`OutlookAI-Indexed`,
from `CP-22C-FROZEN-CLOCK`), 49 of 49 each, and after the merge of .NET 11 `20261118-120100-unindexed-71c5d612ac23`
(`OutlookAI-Unindexed`, from `CP-18B-FROZEN-CLOCK`) and `20261118-120100-indexed-71c5d612ac23` (`OutlookAI-Indexed3`,
from `CP-24C-FROZEN-CLOCK`), 51 of 51 each. At `4b4cbf0` the choice after the body was never made - one request,
on `OutlookAI-Indexed` and `OutlookAI-Unindexed` both - because the pane asked the inspector through `IOleWindow`
whether its window was visible; `919d116` asks the pane's own window. Twice, at `ef70ea5` on `OutlookAI-Indexed2`
and at `beb2dc5` on `OutlookAI-Indexed`, `LiveHeadlessComposeParityTests` counted Outlook's visible windows going
from 1 to 3 while the MCP server composed a draft without showing it, and failed. It was not the draft. At
`ea135b9` the tests named what they counted: a `tooltips_class32` window, 94 by 18 pixels at 500,402, and its
`SysShadow`, on Outlook's own thread, there as soon as the pane test had closed its compose window and still
there at both headless tests, which counted 3 before and after - as most of the passing runs before had. A
tooltip comes up at the pointer, which nobody moves on a test machine; when this one came up during a headless
test rather than before it, the test failed. The pane test now moves the pointer to the screen's bottom-left
corner, on the taskbar, before its compose window comes up and after it closes; at `bfc7fa0` it left only
Outlook's main window on screen, and both headless tests counted 1 before and after, on `OutlookAI-Unindexed`
and `OutlookAI-Indexed3` (`20261118-121845-unindexed-d1e0b1bcabf3`, `20261118-121845-indexed-d1e0b1bcabf3`, 51
of 51 each). The guard `4b4cbf0` and `919d116` added - the pane left the Word editor of a compose window nobody
sees alone - was not what the failing count was about, and it is gone since 2026-12-21 (Q248): since Q225 the pane
chooses only after a click in it, which the pane of a window nobody sees cannot get. Since Q230 (a), decided on the
maintainer's behalf on 2026-11-30, the count leaves out a tooltip and its shadow by their class - `tooltips_class32`,
WinForms' copy of it and `SysShadow` - as the add-in's check before its registration question does, and the tests'
window listing names what it left out. The pane test still moves the pointer, for a tooltip of a class the count does
not know. Two runs on
`OutlookAI-Indexed` from `CP-24C-FROZEN-CLOCK` on 2026-12-15, with `-WithAddIn` and the same draft, signature,
headless and pane tests, 53 of 53 each, show it. In `20261215-140404-indexed-c837a9f09a95` the pane test moved
the pointer, no tooltip came up, and every listing left nothing out. `20261215-142142-indexed-c7b6d32a5743` ran a
commit made for the measurement alone and not landed, which left the pointer where it rests: the pane test left
Outlook's `tooltips_class32` at 500,402 to 594,420 and its `SysShadow` at 500,402 to 599,425 on screen, and the
second headless test, during which a new shadow came up with the tooltip, counted 1 window before and after and
listed both as left out.

**Checkpoint `CP-03-OUTLOOKAI-INSTALLED` once `-Phase FirstRun` prints `ADDIN-READY`.** `CP-05-ADDIN-TRUSTED`
is no longer a separate manual step - the trust entry is part of the scripted install - and the name
survives only as the hand-built guest's history.

### 2.4 The guest's index state

One script sets it, **`Testbed/guest/Set-OutlookIndexingDisabled.ps1`**, with
`Testbed/guest/SearchCrawlScope.cs` staged beside it, Outlook closed, and **before the corpus is built**
(`Testbed/README.md` section 1, step 7b). On the unindexed guest **`-Execute`** writes the documented Group
Policy `PreventIndexingOutlook = 1` **and** a user EXCLUDE rule for `mapi16://{SID}/` through the
Crawl Scope Manager API - the writer Indexing Options itself uses, which runs inside the service and
so is not stopped by the registry ACL that stops an administrator. On the indexed guest
**`-Enable -Execute`** writes the inverse: policy 0, a search root and a user INCLUDE rule. Either
way the script then asks the service whether the scope is now in or out, and throws if it does
not agree. Both **leave the indexer running**, because stopping the Windows Search service produces
a machine with no search rather than a mailbox search has not been told about, and the product
takes a different code path there. Section 8 item 21 keeps that distinction from collapsing.

> **MEASURED 2026-09-24 on `OutlookAI-Indexed` (Q69) - why no guest was ever indexed, the fix, and
> the exclusion measured on a guest that is.** Evidence in `.work/aa5e-2026-09-24-q69-index-scope/`
> and the script's banner.
>
> 1. **The cause: every Outlook the testbed ever started was elevated.** An elevated Outlook does
>    not use Windows Search - no rule, no store pushed, `Store.IsInstantSearchEnabled = False` -
>    while the same Outlook started without elevation adds a root and a user INCLUDE rule for
>    `mapi16://{SID}/` within seconds and pushes every item of its profile's stores. The testbed's
>    only route into session 1, `Testbed/guest/Register-InteractiveTask.ps1`, ran everything at
>    `RunLevel Highest` - still its default; `-RunLevel Limited` exists since the same day, and the
>    live tier runs at it (`Testbed/README.md` section 4c). Controlled A/B and the evidence: section
>    8 item 22.
> 2. **The fix is the documented writer, in both directions.** `-Enable -Execute` adds the root and
>    the INCLUDE rule through the Crawl Scope Manager API and the service confirms it (`included=True
>    reason=USER`); the registry afterwards holds, value for value, what the non-elevated Outlook
>    wrote and what the maintainer's workstation holds. **A rule alone crawls nothing**: with the
>    scope in, the catalog stayed at zero Outlook rows for four minutes with Outlook closed and for
>    six more with Outlook running ELEVATED - the index moves only while a NON-elevated Outlook
>    runs, which is why `Testbed/README.md` section 1 step 8c starts it with
>    `Testbed/guest/Start-OutlookUnelevated.ps1`. Started that way, Outlook queued ~19,800 item
>    notifications in its first minute and the corpus was fully crawled 7.6 to 9.6 minutes after its
>    start (four runs); "finished" is the catalog's queues at 0, its status back to IDLE and the row count
>    standing still, all three, which is what `-Verify` now requires for `INDEXED` (section 8 item 22).
> 3. **The exclusion, from the indexed checkpoint - and the ORDER is the finding.** Five ways, each
>    from `CP-10-INDEXED` (20,048 Outlook rows: corpus 20,028, identity store 4, tier store 16),
>    Outlook closed, then watched with Outlook closed and - all but R - with a NON-elevated Outlook
>    running on top, the one that registers itself (`task3-variant-*.txt`):
>
>    | | what was written | the scope, per the service | the 20,048 rows | with the self-registering Outlook, then a reboot |
>    | --- | --- | --- | --- | --- |
>    | U | the user EXCLUDE rule alone | out (`USER`) at once | **purged by the indexer itself**: 0 rows 4.2 min after the rule | stayed out, 0 rows, nothing queued |
>    | R | the same rule, then a WSearch restart a second later | out (`USER`) | **nothing purged** - 20,048 after 6.5 min | (not run) |
>    | S | the script as it stood: policy 1 + rule + restart, in one go | out (`USER`) | **nothing purged** - 20,048 after 6 min | stayed out; still 20,048 after 5 min of Outlook and a reboot |
>    | P | `PreventIndexingOutlook = 1` alone, + restart | **still IN** (`USER`) | nothing purged | still in, still 20,048 |
>    | N | the script now: rule, wait for the purge, then policy and restart | out (`USER`) | **0 rows 4.5 min after the rule**, then `UNINDEXED` | stayed out, 0 rows; `UNINDEXED` again after the reboot |
>
>    So the purge of a newly excluded scope is work the service holds and **loses in a restart** -
>    and does not redo afterwards: R and S still held every row after a reboot. `-Execute` therefore
>    writes the rule, waits for the purge, and only then writes the policy and restarts (its
>    `-SelfTest` pins that order); a purge that does not finish in `-PurgeMinutes` stops it before
>    either. The way out when rows outlived an exclusion anyway is `-Execute -RebuildCatalog`:
>    `ISearchCatalogManager::Reset` took S's 20,048 rows out at once, and the catalog re-crawled its
>    other 431 items in about two minutes. **The policy is not a crawl-scope rule**: on its own it
>    leaves the scope IN and purges nothing - what it does is make Outlook's own
>    `Store.IsInstantSearchEnabled` read `False`, as did every exclusion above. **And the exclusion
>    holds against Outlook**: in U, S and N a non-elevated Outlook - which registers an INCLUDED
>    scope within seconds - ran five minutes on top and left it excluded. On a guest that was never
>    indexed (`CP-09`, no rule), the policy ALONE kept a non-elevated Outlook from registering at
>    all - six minutes, no rule, no row, the same after a reboot - so the unindexed guest's recorded
>    state (policy only) already holds against either kind of Outlook; what the policy cannot do is
>    exclude, or purge, a scope something else included. Not established:
>    whether the policy would also stop the purge (R shows the restart alone does), and why
>    `EnumerateScopeRules` stops listing the mapi16 rule once it excludes while
>    `IncludedInCrawlScopeEx` and `WorkingSetRules` both show it - `-Verify` judges by the former
>    and prints the registry beside it.
> 4. **`OutlookAI-Unindexed` - DONE 2026-09-24, exactly as this item prescribed, and checkpointed
>    `CP-14-EXCLUDED-BY-SCOPE-RULE`** (child of `CP-10-IDENTITY-ACCOUNT`, which it was restored to
>    first: the checkpoints after it carry faulty populations - section 4.1).
>    Before: the policy only - `PreventIndexingOutlook = 1`, the service reporting the scope
>    `included=False reason=UNKNOWNSCOPE`, no Outlook row, and `-Verify` printing the policy-only
>    caveat. The steps: `Set-OutlookIndexingDisabled.ps1` and `SearchCrawlScope.cs` staged into
>    `C:\OutlookAI-Q5\`; `Testbed/host/Restart-Guest.ps1 -Execute -CancelLogonPrompt` (Outlook was not
>    running; the guest restarted without force, 27 s); `-Execute` elevated over PowerShell Direct -
>    the user EXCLUDE rule, and the service answered `included=False reason=USER` at once, though
>    that guest has NO search root for the scope (the indexed guest's exclusions all had one); `no
>    Outlook row in the catalog: nothing to purge`; the policy already 1; `WSearch` restarted. Then
>    `-Verify`, twice (3 minutes apart, and again 1 minute apart immediately before the checkpoint):
>    **`UNINDEXED`, reason `USER`, no caveat**, 0 Outlook rows, the catalog IDLE with 430 other items,
>    `WorkingSetRules\18 include=0` in the registry, Outlook closed.
>    `.work/aa5e-2026-09-24-q69b-runlevel-unindexed/`. Nothing else was run there - no
>    `Start-OutlookUnelevated.ps1` - and with the rule in, that guest's index state no longer depends
>    on how its Outlook is started (items 1 and 3). **The live tier's populations, the SDK and the
>    settings file are NOT in `CP-14`** - they were built after `CP-10` - so steps 8a to 9 of
>    `Testbed/README.md` section 1 run again from it.
>
> **MEASURED 2026-09-24 on `OutlookAI-Indexed` (Q68) - the registry half was exercised, and three
> things changed.** Full evidence in the script's banner.
>
> 1. **An administrator cannot write the crawl-scope rule at all.** The crawl scope manager's
>    keys (`SystemIndex`, `WorkingSetRules`, each `WorkingSetRules\<n>`, `SearchRoots`,
>    `DefaultRules`) grant `BUILTIN\Administrators` **ReadKey only**; `SetValue` belongs to
>    `SYSTEM`, `NT SERVICE\WSearch` and `TrustedInstaller`. The exact write the script made -
>    `New-ItemProperty -Name Include -PropertyType DWord` on a rule key - failed from an elevated
>    session with *"System.Security.SecurityException: Requested registry access is not
>    allowed"* (tried as a no-op on an existing `csc://` rule). **So the script's second layer
>    could never have worked**, and on the first machine that had a rule, `-Execute` would have
>    written the policy and then thrown - before the restart and before any verification. It is
>    now read-only; `-SelfTest` pins that the file writes nothing under those keys.
> 2. **The "indexed" guest has never been indexed.** No `mapi16` rule in any container, and
>    `mapiRows=0 mailRows=0` on two readings ten minutes apart, nine days after its 20,000-item
>    corpus was built. Outlook did not put itself into the crawl scope with its UI open for 10
>    minutes on the tier profile, 8 minutes on the corpus profile (Explorer fully loaded), or 5
>    more with the policy set; nor after the community-reported 25H2 key
>    (`HKLM\SOFTWARE\Microsoft\Windows\CurrentVersion\Search\SetupCompletedSuccessfully = 1`,
>    absent on the maintainer's workstation too, which has the rule); nor after the documented
>    *Default indexed paths* policy value was written for `mapi16://{SID}/` and `gpupdate /force`
>    run. The maintainer's workstation, on the same Windows release, **does** carry the rule.
>    Why a freshly built guest never gets one was **not established** here - it is now: every one
>    of those Outlook starts was elevated (the Q69 block above, and section 8 item 22).
>    `-Verify` used to call this state `SETTLING`, "wait and re-run", which never converges; it now
>    has its own verdict, **`NOT-IN-SCOPE`**, reported as a failure.
> 3. **So the 2026-09-16 `UNINDEXED` on the other guest proves less than it read.** It proves that
>    guest holds no Outlook row. It does not prove the policy excluded anything: its twin shows
>    the same zero rows with no policy at all. `-Verify` now prints that caveat under `UNINDEXED`
>    whenever no `mapi16` rule exists.
>
> Also measured the same day: `-RebuildCatalog`'s recipe (`SetupCompletedSuccessfully = 0` under
> `HKLM\SOFTWARE\Microsoft\Windows Search`, then a service restart) **does** trigger a full reset -
> Windows Search logged 1008 and 1004 *"{Reason: Full Index Reset}"*, and `Windows.db` went from
> 31.6 MB to 0.6 MB. That step was INFERRED until now.

**Run it BEFORE `Build-Corpus.ps1`.** Excluded first, no corpus row is ever crawled, so there is nothing
to purge and nothing to wait for. A guest that was crawled already can be excluded as well: `-Execute`
writes the rule, waits the purge out - about four and a half minutes for 20,048 rows - and only then
restarts the service, and `-RebuildCatalog` is the documented reset when rows outlived an exclusion made in
the wrong order (item 3 of the Q69 block above). The policy on its own removes nothing.

**Three things that could undo an exclusion or that it changes besides** (established 2026-09-16). The first
two concern a rule in the registry, so an exclusion made through Indexing Options; the script writes none
there:

* **The registry rule can be silently clobbered.** Crawl-scope state lives in a shared memory
  view with the registry as backing store (`ISearchCrawlScopeManager2::GetVersion` "does not
  result in a cross-process call" and hands back a mapped view). So any other crawl-scope client
  calling `SaveAll()` can rewrite `WorkingSetRules` from its own in-memory copy and undo
  `Include = 0`. The supported equivalent is `AddUserScopeRule(url, fInclude: FALSE, …)` then
  `SaveAll()` - unreachable from PowerShell 5.1 without hand-declared COM vtables.
* **`RevertToDefaultScopes()` deletes the rule outright**, and there is no default to fall back
  to: the `mapi16` rule is `Default = 0` and no `DefaultRules` entry for `mapi16` exists anywhere.
* **`PreventIndexingOutlook` is machine-wide and is not indexing-only.** It is an HKLM `Machine`
  policy with no per-user variant, so it hits **every** Windows account on the guest - unlike the
  per-SID `mapi16` rule. And Outlook reads it itself and switches its own UI to built-in search,
  surfacing a banner about search performance. That does not change what this product measures
  (the server queries the catalog directly, not Outlook's UI search), but it does mean mechanism
  one is a **client-behaviour change**, not purely a scope change.

**Delegate mailboxes are governed separately** and `PreventIndexingOutlook` does not reach them:
`Search.adml` says in terms that "the 'Enable Indexing of Uncached Exchange Folders' has no effect
on delegate mailboxes. To stop indexing of online and delegate mailboxes you must disable both
policies" - the second being `PreventIndexingUncachedExchangeFolders`, same key, **inverted
polarity**. No guest has a delegate mailbox, so nothing here depends on it today; it is recorded
because the delegate stores are the ones the tier treats as read-only production data.

**The script REFUSES while Outlook is running**, and that refusal protects the guest rather than
the measurement: Microsoft documents that the PST provider is "very sensitive to the indexing
state changing while the PST is open", and that if it changes "the PST may end up kicking off an
installer to repair Outlook". Close it with **`Testbed/host/Restart-Guest.ps1 -VMName <guest>
-Execute`**, which quits Outlook the way mailbox-safety rule 7 describes and then restarts the guest
without forcing anything - **never** `taskkill` it, and never `shutdown /r /t 5`, which is a forced
close by another name (Microsoft: a timeout above 0 implies `/f`).

**Verify by asking the INDEX, not the registry.** `Set-OutlookIndexingDisabled.ps1 -Verify` runs
a control probe, a scoped-MAPI probe and a scope-free mail probe through the same
`Search.CollatorDSO` provider the product uses, **twice**, `-SettleMinutes` apart - because a
machine believed unindexed while it is quietly still indexing produces measurements that look
fine and mean nothing. It returns five verdicts, and **three of them are not answers**:
`SETTLING` and `NO-INDEXER` both mean "ask again", not "pass", and `NOT-IN-SCOPE` (added
2026-09-24) means "asking again will not help - Outlook is not in the crawl scope at all".
Reading back the settings that were written proves nothing; neither does a single zero.
Cross-check with `outlook_health`'s `index.perStore[]`. `-SelfTest` drives the verdict table with synthetic readings on any machine.

**That verification needs an x64 host** - the `Search.CollatorDSO` provider has no 32-bit
in-process form, so a 32-bit PowerShell cannot load it. This is a precondition of every index
check on the guest, not only of the build.

### 2.5 The Outlook profiles

Two profiles are needed on each guest:

* a **corpus profile with no mail accounts at all** (section 1.2), and
* a **tier profile** with the dummy account.

Set Outlook to "always use this profile" and switch by changing that setting, not by prompting:
a prompting profile cannot be driven over COM. The Mail control panel works and was the assumed
route.

**All of it is scripted, and all of it has run on a guest.** The first attempt went through Extended
MAPI's `IProfAdmin` and failed with `E_NOINTERFACE`, because the project's own interop declared a wrong
interface id (`Testbed/guest/OutlookMapiInterop.ps1`, its REOPEN section); nothing was rebuilt on it. The
scripts of today ran on `OAI-UNINDEXED` on **2026-09-24**, each from a fresh restore of
`CP-05-CORPUS-B-CLEAN-UNINDEXED`:

| Step | Route | What the guest run showed |
| --- | --- | --- |
| Switch the default, prompt off | `Testbed/guest/Set-DefaultOutlookProfile.ps1` - the HKCU `DefaultProfile` and `PickLogonProfile` values | **Works end to end.** Both values written and read back; a profile that does not exist is refused with the key's own last-write time unchanged; a running Outlook is refused. After a restart Outlook opened the named profile with no prompt, and COM agreed: `CurrentProfileName`, `Accounts.Count`, the store names. |
| An account-less profile | `outlook.exe /PIM <name>` | **The route, and measured again.** Opens the new profile with no dialog at all ("Outlook Today", on a guest whose default stayed `CorpusProfile` - `/PIM` does **not** change the default). It names its one store `Outlook Data File`; both guests' `CorpusProfile` were made this way. |
| A named PST into an existing profile | `Testbed/guest/Add-OutlookPstStore.ps1` - `NameSpace.AddStoreEx`, then a root-folder rename (section 2.6) | **Works, every path, unchanged.** `AddStoreEx` returned at once (the spin it warns about did not happen); `Store.DisplayName` followed the rename, `@` included; a re-run is a no-op, a new name renames without a second attach, a taken name or the wrong profile is refused before anything runs. |
| An account-less profile from a `.prf` | `Testbed/guest/New-OutlookProfile.ps1` | **The import works; the profile it makes does not open unattended.** Outlook consumes `ImportPRF` within 5 s, creates the profile and every named PST - two in one `.prf` - and then stops on its **"Email Account Setup"** dialog, at that start and every later one, with First-Run absent and again with it put back. COM reads "You are not connected". `-Execute` now **refuses** unless `-AcceptAccountWizard`, and names the `/PIM` route. |
| The tier profile and its POP3 account | `Testbed/guest/New-TierProfile.ps1 -Execute` - `tier-profile-forcepst.prf`, the default since 2026-09-24, and the `ForcePSTPath` it now writes - then one Outlook start, then `Testbed/guest/Rename-OutlookStore.ps1` | **Works from the scripts alone - proven from `CP-02` twice on 2026-09-24.** Imported at Outlook's first start on the machine: `C:\OutlookAI-Tier\Outlook.pst` minted and bound in that start (COM `DeliveryStore` and its Drafts resolve), renamed `tier@vm.invalid`, every `-Verify` check passing. Imported at a later start instead, the account stayed **unbound** until the start after - `-Verify` failed on it until then. |

So **the corpus profile is `/PIM` plus `Add-OutlookPstStore.ps1`**, then - after a guest restart,
because it refuses while Outlook runs - `Set-DefaultOutlookProfile.ps1` to make it the default. That
is also exactly how both guests' corpus profiles already exist.

**And the tier profile comes FIRST, at Outlook's first start on the machine** (Testbed/README.md
section 1 has the order and the two runs behind it). Three things about it a rebuilder meets:

* **Until 2026-09-24 it could not be rebuilt from the repository.** The working route needs
  `ForcePSTPath` - the directory Outlook mints an unnamed PST into, `REG_EXPAND_SZ` under
  `HKCU\Software\Microsoft\Office\16.0\Outlook` - and nothing under `Testbed/` set it; both guests
  got it from hand-run scratch scripts, which also defaulted to the wrong template by passing the
  right one explicitly. `New-TierProfile.ps1 -Execute` now writes it and reads it back, refuses a
  template that names a PST service or `DefaultStore` (the shape measured to leave `DeliveryStore`
  NULL), and `-Verify` requires the account's delivery store to be the profile's only PST, under
  `ForcePSTPath`. **The hand-run scripts also did damage worth knowing about:** they created the
  Outlook key with `New-Item -Force`, which on an existing key deletes every value under it - and
  `CP-05` is missing exactly the three values `Set-OfficeFirstRunSuppressed.ps1` writes inside that
  key (the classic-Outlook pins), while everything it writes elsewhere is present.
* **`ForcePSTPath` outlives the tier build.** It is per-user, so the corpus profile's `/PIM` store is
  minted there too: in the tier-first rehearsal and on `CP-05` it is `C:\OutlookAI-Tier\Outlook Data
  File - CorpusProfile.pst` (made corpus-first, before the value existed, it went to
  `Documents\Outlook Files`). Harmless - the tier's `-Verify` judges the profile's own PSTs, not the
  directory - but it is why a corpus lives in a directory called `OutlookAI-Tier`.
* **The account binds late when the import is not Outlook's first start.** In the corpus-first
  rehearsal the import start showed Office's one-time "Check out our new look" dialog, reached no
  account (no POP3 prompt), and left `DeliveryStore` NULL; the next start raised the POP3 prompt and
  bound it. The dialog is the likely cause, not a proven one. If a rebuild must import late:
  restart, start once more, and re-run `-Verify`.

**The hub has no Archive folder until something asks for one** (Q75, measured read-only
2026-09-24 on the rehearsed tier profile). The product resolved a store's designated Archive folder
with the undocumented `Store.GetDefaultFolder(39)` (`McpServer/OutlookAI.Core/Com/ArchiveFolderResolution.cs`).
On the hub PST - which had no `Archive` folder - that call **returned a folder named `Archive` at
the store's root, which it had just created**, and it passed the product's own verification (same
store, a mail folder, none of the core defaults). The verification step then also created
`Junk Email`: its `GetDefaultFolder(23)` is the only call there that names that folder. A second
resolution returned the same folder and created nothing. The same `GetDefaultFolder(23)` ran in
every search's freshness sweep, and in the count tripwire's census.

**Fixed the same day (Q84, maintainer decision (c)): a read-only lookup never creates a folder.**
On a store that is not Exchange, the product and the live tier now look a default folder up
without asking Outlook for it, and ask only once it is proven to exist (`SpecialFolders.Resolve`:
the store's `PR_VALID_FOLDER_MASK` for Inbox, Outbox, Sent Items and Deleted Items; the entry ids
designated on its Inbox for Drafts, Archive, Junk Email and the Sync Issues folders). An Exchange
store is asked exactly as before. What that changes here:

* `LiveMoveArchiveTests.ArchiveResolution_AllFiveStores_ReadOnly` answers
  `NoDesignatedArchiveFolder` for a PST without one, and asserts that the store's folder list
  reads the same after the lookup as before it. It is read-only on a PST now.
* `archive_mail` is the one path still allowed to create the folder, because it moves mail into
  it - and it reports that in `createdFolders`. The two archiving tests (the T2 move chain and the
  T3 stdio test) expect `createdFolders` exactly when the hub had no Archive folder at their start,
  so on a fresh guest the first of them to run creates it and the second finds it.
* The census and the artifact sweeps look default folders up the same non-creating way, so neither
  adds `Junk Email` - or a Sync Issues folder - to a bystander any more. A folder the zero-artifact
  count cannot prove exists on a non-Exchange store fails the count loudly instead of reading as
  empty.
* So do two checks inside write tools (decision A, direction 1): `update_draft`'s and
  `discard_draft`'s "the item is in Drafts", and `move_mail`'s "the target is not Deleted Items or
  the Outbox". Neither creates the folder it compares against, and a check that cannot be made
  refuses - `drafts_folder_unreadable`, `TargetGuardUnreadable`, and since 2026-12-28, for a folder on
  the way up that does not read, `item_folder_unreadable` and `TargetPathUnreadable`; the move check
  used to let the move through. On a guest, `LiveUpdateDiscardTests` now depend on the Drafts entry id designated on the
  hub's Inbox: if they refuse the hub's own drafts as `not_in_drafts_folder`, the designation is
  not where MS-OXOSFLD 2.2.3 puts it on this kind of store.

The hub keeps its Drafts designation on its Inbox, where the specification puts it: all ten
`LiveUpdateDiscardTests` pass on a guest. A data file without an Inbox keeps it on its true root folder
(section 8 item 25).

Two things the runs showed about the machine rather than the scripts, recorded here because this
is where a rebuilder meets them:

* **Every start of the tier profile raises the POP3 logon dialog** ("Internet Email - tier", "Enter
  your user name and password for the following server"): the account points at 127.0.0.1:110 and
  stores no password. It did **not** block COM - the read above ran with it on screen.
* **Reading an e-mail address over COM can raise Outlook's object-model guard** - "A program is
  trying to access email address information stored in Outlook", Allow / Deny - and that prompt
  **blocks the call that raised it** until a human answers. It happened on 2026-09-24 when a probe
  read `Account.SmtpAddress`; the same read did not prompt on 2026-09-15. **`CP-05`'s saved memory
  already carries one**: the checkpoint's Outlook (running since 2026-09-16 02:11:41) shows that
  prompt the moment the checkpoint is restored, before any COM call. Defender's signatures on this
  guest are 372 days old (last updated 2025-09-17 - it has no network), and an out-of-date antivirus
  is Microsoft's documented trigger for the guard; that it is the trigger HERE was not proven.
  **Anything that reads addresses on these guests should expect it - the live tier does.**

`Testbed/README.md` section 4b is the summary; `Docs/research/profile-automation-research.md` is the
evidence with every claim labelled by source. Run `New-OutlookProfile.ps1 -Preflight` first - it
reads only, makes no COM call and no MAPI call, and needs no checkpoint.

### 2.5a `ImportPRF`: Outlook clears it itself - measured - and it is cleared anyway

**The worry.** The profile scripts build profiles by pointing `ImportPRF` (under
`HKCU\...\Outlook\Setup`) at a `.prf` that carries `OverwriteProfile=Yes`. If Outlook read that
value at every start and never removed it, every later start would rebuild the profile from the
file, and a store attached or filled since - the corpus - would stop being part of it: no `.pst`
deleted, a corpus that has apparently vanished, and a ~13-minute rebuild of 20,000 items.

**MEASURED 2026-09-24 on `OAI-UNINDEXED`: Outlook REMOVES `ImportPRF` within 5 s of the start that
imports it.** Sampled every 5 s through a plain first start and through a `/PIM` first start - gone
at the first sample both times, with the new profile already listed. And the tier profile had
already answered it after the fact: `New-TierProfile.ps1 -Execute` set the value at 2026-09-15
19:54:37 (its own log), Outlook imported at 19:54:43, and the value has been absent ever since, with
First-Run present and the `Setup` key last written at 19:57:59, three minutes after that start - while
nothing in the repository, or in the scratch that drove the guest, ever removes it. **CLEARED.** So
on the normal path no later start re-imports.

**It is cleared anyway** - the maintainer's choice: remove it regardless of the answer, and do not
make the protection depend on anyone remembering a flag. Three places, none of them a flag:

* **`-Verify` removes it.** `New-OutlookProfile.ps1 -Verify` and `New-TierProfile.ps1 -Verify` take
  out a lingering `ImportPRF` that names their own `.prf` - but only once First-Run is back, because
  removing it before Outlook has read it cancels the import itself. Run `-Verify` too early and it
  FAILS, says the import has not happened yet, and leaves the value exactly where it was (measured).
* **`Testbed/guest/Build-Corpus.ps1` refuses while it is set** - a third preflight precondition,
  fail-closed (an unreadable value refuses too, because nothing downstream ever re-checks it), and
  **not** skipped by `-SkipPreflight`. The corpus is precisely what a rebuild would detach.
* `New-OutlookProfile.ps1 -ClearImportPrf -Execute` still removes it by hand, unconditionally.

The reasoning lives beside the code that acts on it: `Resolve-ImportPrfClearance` in
`Testbed/guest/ScriptHelpers.ps1`, which `New-OutlookProfile.ps1` and `New-TierProfile.ps1` share,
and `Test-CorpusImportPrfGuard` in `Testbed/guest/Build-Corpus.ps1`, each walked by its scripts'
`-SelfTest`.

**AutoArchive is off by policy, in both profiles**: `Testbed/guest/Set-OfficeFirstRunSuppressed.ps1`
(`Testbed/README.md` section 1, step 4b) writes it since 2026-12-30. It is a client-side actor that
moves items out of a PST on a schedule, and to a before/after census that is **indistinguishable
from mail loss** - the count tripwire would fail a run over Outlook tidying up on its own. The guests
built before that carry no AutoArchive setting at all - no policy, no preference, none in any profile, read
the same day from the frozen checkpoints of both kinds, whose disks hold no archive file either - so there
Outlook's own default holds, which is off since Outlook 2010 (Microsoft's KB 830119).

### 2.6 The stores

**NARROWED 2026-09-15, deliberately and with the boundary written out rather than left to
precedent.** The old text said: *"Add every store through Outlook itself. Do not improvise a
script."* The rule's real subject is **items in a mailbox that matters** - ad-hoc shell code
deleting real mail is what it was written for - and creating an empty data file on a disposable
guest is a different act. So the line now runs between items and stores, not between GUI and
script:

* **No script may create, delete, move or modify an ITEM.** That is unchanged, absolute, and
  `AGENTS.md` mailbox-safety rule 1 remains the authority: item mutation goes through the tested
  helpers or the shipped MCP tools, never through improvised code.
* **Creating a NEW, EMPTY store on a testbed guest is permitted from a script**, provided the
  script verifies which machine and which account it is running as before it writes anything.
  `Testbed/guest/Add-OutlookPstStore.ps1` and `New-OutlookProfile.ps1` are that, and they refuse
  unless logged on as the guest's own account.
* **Attaching an existing store that already holds items is NOT covered by this narrowing.** It
  is one step from there to a script that opens a real mailbox, which is where the original rule
  came from.
* **ONE ADDITION, written out because Q70 needs it (2026-09-24): a store this testbed created may be
  attached to the guest's OTHER profile as well - while it still holds no items.** The generator
  builds only in the account-less corpus profile and refuses, with no override and rightly, any
  profile holding an account; the tests run in the tier profile. So every store that gets a
  generated population - the hub, the bystander, the identity store - has to be mounted in both,
  as a corpus store is. And the hub cannot simply be created in the corpus profile, because only a
  store Outlook mints in the tier profile becomes the dummy account's delivery store. The line is
  drawn at EMPTY, as the one above is: attach the store to its second profile straight after it is
  created, before any population is built into it and before any test has run against it. Section
  3b gives the order. `Add-OutlookPstStore.ps1` is what does it - `AddStoreEx` opens a file that is
  already there instead of creating one - and it still never reads, moves or deletes an item.
  **A store that already holds items is still never attached by script, whatever its origin:** if
  a profile ever has to be rebuilt around a populated store, add that store through the GUI and
  say so in the session log. **This ADDS to the line drawn above rather than reading it more
  generously, and the maintainer should see it as an addition.**

**Why write the boundary out rather than just permitting it.** A rule narrowed by precedent keeps
narrowing - the next person reasons "it's only a store" and then "it's only one item". A rule
narrowed by text stops where the text stops.

The GUI route (File > Account Settings > Data Files > Add) remains correct and is what to use if
you are building a guest by hand.

> **HOW THE TIER STORE GETS ITS NAME, measured 2026-09-15.** Outlook names the store it mints
`Outlook Data File`, and the tier profile REQUIRES Outlook to mint it (only a store Outlook mints
gets bound as the account's delivery store). So the name is set afterwards, by
`Testbed/guest/Rename-OutlookStore.ps1`, and this works:

* `Store.DisplayName` is read-only, and `PropertyAccessor.SetProperty` on `PR_DISPLAY_NAME_W` is
  widely reported blocked - but **renaming the store's ROOT FOLDER does work, and
  `Store.DisplayName` FOLLOWS.** No source could answer that; it is now measured.
* The `@` is accepted: the store reads `tier@vm.invalid` over COM.
* The account's `DeliveryStore` reports the new name too, so renaming does not break the binding.

**`Testbed/guest/Add-OutlookPstStore.ps1` is the script that adds a store**, on the permitted side of the
line above: it creates a **new, empty** PST file, registers it in the profile and renames the store's root
folder, because the display name has to be exact. It reads, moves and deletes no item, and it refuses to
run on a machine that is not logged on as the guest account. It ran on a guest on 2026-09-24, every path
(section 2.5's table), and steps 4e and 7 of `Testbed/README.md` section 1 use it.

Naming matters more than it looks:

* **The hub store must be named exactly the dummy account's SMTP address.** Several tests use
  `testHubStoreDisplayName` as an address (`NewDraft(Hub, Hub, ...)`, `FindAccountBySmtp(Hub)`),
  so the hub PST has to be called something like `test@vm.invalid` literally. **Outlook accepts
  `@` there**: measured, section 8 item 2. `.invalid` is guaranteed unresolvable by RFC 2606, so a misconfiguration cannot leak mail
  anywhere.
* **The dummy account's delivery store must be a separate throwaway PST**, not a corpus store.
  An account delivering into the corpus store can flip that store's `IsDataFileStore`, and
  `CorpusSafety` reads that property as one of four independent facts it requires before it
  will write anything. In the TIER profile, that is. **Attached to the account-less corpus profile
  the same PST passes - ANSWERED on `OutlookAI-Unindexed`, 2026-09-24** (section 4.1, step 6): the
  hub, the bystander and the identity store were each "accepted as a corpus target (bound profile:
  'CorpusProfile')", `profile accounts: 0`, `delivering into this store: 0`.
* **A PST attached with `AddStoreEx` has almost no default folders, and nothing may ask Outlook for
  one.** Measured the same day: the bystander held Deleted Items and nothing else - no Inbox, no Sent
  Items, no Drafts, no Junk Email - and `Store.GetDefaultFolder` then CREATED Drafts and Junk Email in
  it and, for the Inbox, handed back the PST's hidden non-IPM root. Only a store Outlook mints as a
  profile's default (the hub, `C:\OutlookAI-Tier\Outlook.pst`) has the full set. The generator no
  longer asks: it finds a default folder only through the store's own designations (the product's
  non-creating `SpecialFolders.Resolve`), and gives a store that lacks one a visible stand-in
  (section 3b). For the bystander that absence is its point (section 1.3); for the identity store it
  is a defect with a decision attached (section 3b, "The identity store has no Inbox").
* **The bystander is named as an `.invalid` address too**, e.g. `bystander@vm.invalid`, and so is the
  identity store. Section 1.3 says why: the product finds a small store in the index only through
  mail addressed to it, and only for a name shaped like an address. Only the corpus - big enough to
  dominate the index's discovery sample - may keep a plain name.
* **The bystander is DECLARED, and is never the hub.** It goes in `bystanderStoreDisplayNames`,
  which denies it every write and keeps it censused; on a test guest it goes in
  `expectedStoreDisplayNames` as well, because that is the list `outlook_health` and `list_accounts`
  read. **Naming it in only the bystander list does NOT refuse the tier** - the census adds declared
  bystanders back in - and a store named only in `expectedStoreDisplayNames` is inside the
  identity-draft grant, which is the identity account's legitimate shape; section 1.3 has the one
  case that does refuse. The same declaration applies to `Corpus A`.

**Populate the hub and the bystander with the generator**, not by hand: `corpus-build --population
hub` and `--population bystander` build a small, tagged, deterministic population into each (section
3b). The identity store gets `--population identity` once section 2.8b has built it - and, since
2026-09-24, once it has a real Inbox (section 3b).

### 2.7 The mail sink - Inbucket 3.1.1

**The sink is a ready-made open-source program, not code in this repository, and that is the
maintainer's decision (2026-09-24).** A loopback SMTP-plus-POP3 server is a few hundred lines of
RFC 1939 whose failure modes - dot-stuffing a body line that begins with a period, UIDL identities
that move when the store is recreated, `STAT` octet counts - produce INTERMITTENT wrong answers
against Outlook, the fussiest POP3 client there is. Asked for a sink, the maintainer asked for "a
simple ready made open source tool... as simple as possible" rather than a new source of those.
It is media, recorded in `Testbed/MEDIA.md` under the Dependencies carve-out they confirmed.

**Which one, and why.** Three were read at the source of the release that would be pinned:

| | **Inbucket 3.1.1** | Mailpit 1.31.2 | smtp4dev 3.15.0 |
| --- | --- | --- | --- |
| Licence | MIT | MIT | BSD-3-Clause |
| Shape | one static Go binary; 11 MB zip | one static Go binary | self-contained .NET app; 77 MB zip |
| POP3 `PASS` with no password | **accepted** | refused, and the connection closed | refused |
| POP3 with no login configured | on | **off** - it starts only once a login is set | on, with authentication off |
| Which mail a POP3 login sees | **only the mailbox its `USER` names** | every message, to every login | every message, to every login |
| `DELE` | applied at `QUIT`, numbers fixed (RFC 1939) | applied at `QUIT`, numbers fixed | applied **at once**, and the mailbox renumbers |
| `TOP` | implemented | implemented | advertised in `CAPA`, not implemented |
| Hash published by its maintainers | `checksums.txt` on every release | none - only GitHub's computed digest | none - only GitHub's computed digest |
| Starts as a Windows service | no; a scheduled task does it | no | yes |
| Latest release, 2026-09-24 | 2025-12-06 | 2026-09-19 | 2026-03-03 |

Where each row was read: Inbucket `pkg/server/pop3/handler.go` (the `PASS` case checks only that a
`USER` came first; deletes run in `processDeletes` on `QUIT`), `pkg/policy/address.go` (mailbox
naming) and `pkg/config/config.go`; Mailpit `internal/pop3/server.go` (`PASS` with no argument
answers `-ERR must supply a password` and returns, closing the connection; `Run` returns at once
when no POP3 credentials are loaded) and `internal/pop3/functions.go` (every login is served the
latest 100 messages of the whole store); smtp4dev `Server/Pop3/CommandHandlers/PassCommand.cs`,
`DeleCommand.cs` and `CapaCommand.cs`, with no `TOP` handler in the tree.

**Two rows decide it, and neither is taste.**

* **The password.** On an unattended guest an Outlook logon prompt is a hang, and the tier
  profile's POP3 account deliberately stores no password. Inbucket accepts whatever arrives -
  `PASS` with an argument, with an empty one, or with none - so the sink half of the problem
  disappears. With either of the other two a password has to be stored in Outlook, and on Mailpit it
  would also have to match one configured in the sink.
* **Two accounts.** Section 2.8b adds an identity account beside the dummy one, both POP3 against
  this sink. A sink that shows every login every message lets whichever account polls first
  download the other's mail - an intermittent misdelivery that reads exactly like "the mail never
  arrived". Inbucket files each message under its recipient's local part and a login reads only
  that mailbox, so each account sees its own mail and nothing else.

What Inbucket costs in return: it is not a Windows service, so a SYSTEM scheduled task starts it -
Task Scheduler ships with Windows, so this adds nothing - and it releases about twice a year, which
does not matter for a pinned version and is why `-Verify` exists for the day it is bumped.

**Also set aside:** MailHog (MIT; SMTP and a web UI, no POP3, last release 2020-08-11); Papercut
SMTP (Apache-2.0; SMTP capture and a viewer, no POP3); MailDev (MIT; needs Node.js, no POP3);
MailCatcher (MIT; a Ruby gem, no POP3); GreenMail (Apache-2.0; has POP3, needs a Java runtime); and
full mail servers - hMailServer, Stalwart, mox - each far more machine than a sink.

**How it is configured.** Inbucket reads its configuration from `INBUCKET_*` environment variables
and nothing else, and a scheduled task cannot set environment for what it starts, so the task runs
a launcher, `C:\OutlookAI-Sink\run-sink.cmd`, that `Testbed/guest/Install-MailSink.ps1` generates
and whose `-Verify` fails on any hand edit. The dry run prints every value with its reason; the ones
that matter:

| Setting | Value | Why |
| --- | --- | --- |
| `INBUCKET_SMTP_ADDR` / `_POP3_ADDR` / `_WEB_ADDR` | `127.0.0.1:25` / `:110` / `:9000` | loopback only - anything else is an open relay on a test VM. The web UI cannot be switched off, so it is confined too |
| `INBUCKET_MAILBOXNAMING` | `local` | a message for `NAME@anything` is filed under mailbox `name` |
| `INBUCKET_SMTP_TLSENABLED`, `INBUCKET_POP3_TLSENABLED` | `false` | the tier profile sets `SMTPUseSSL=0` and `POP3UseSSL=0`; no `STARTTLS`, no `STLS` is offered |
| `INBUCKET_STORAGE_TYPE` / `_PARAMS` | `file` / `path:C$\OutlookAI-Sink\store` | survives a restart, and its message ids are timestamps - the memory store would reuse UIDLs after every restart |
| `INBUCKET_STORAGE_RETENTIONPERIOD`, `_MAILBOXMSGCAP` | `24h`, `500` | the defaults, written down: uncollected mail is purged after a day |

SMTP accepts mail for any domain, and `AUTH PLAIN`/`LOGIN` with any credentials or none, so the
tier profile's `SMTPUseAuth=0` works as it stands. Messages up to 10,240,000 bytes are accepted; a
live run's largest is a few kilobytes.

**THE MAILBOX RULE, WHICH EVERY ACCOUNT ON THIS SINK MUST FOLLOW.** A POP3 login's `USER` is used
*verbatim* as the mailbox name, and a mailbox name is the recipient's local part, lowercased, cut at
any `+`. So an account's POP3 user name must be exactly its lowercase local part: `tier` for
`tier@vm.invalid` - which is what `Testbed/guest/New-TierProfile.ps1` already sets - and `identity`
for section 2.8b's `identity@vm.invalid`. Get it wrong and nothing fails: the account reads an empty
mailbox for ever, and every arrival wait times out pointing nowhere. `-Verify` prints each account's
mailbox name so it can be compared.

**THE PASSWORD: SETTLED, BOTH HALVES - MEASURED 2026-09-24 ON `OutlookAI-Unindexed`.**

* **The sink half: it accepts anything, measured.** There is no credential store at all; `-Verify`
  logged in with `PASS` alone, `PASS ` and `PASS <anything>`, and all three reached TRANSACTION.
* **The Outlook half: OUTLOOK PROMPTS, AND NEVER CONNECTS.** With the sink up at `-LogLevel debug`,
  two starts of the tier profile each raised "Internet Email - tier" ("Enter your user name and
  password for the following server", User Name `tier`, Password empty), and the sink's log shows
  **no POP3 or SMTP session at all** for the five minutes Outlook ran - only its once-a-minute
  retention scans. Outlook asks before it connects, so the sink's leniency never comes into play.
  The dialog does not block COM, but no mail is ever collected, and every arrival wait would time out.
* **THE FIX, PROVEN: A STORED PASSWORD, WRITTEN BY SCRIPT.** `Testbed/guest/New-TierProfile.ps1
  -StoreSinkPassword -Execute`, with Outlook closed, seals a password - any value - into every account
  of the tier profile whose POP3 server is the sink: the community-documented storage below, with the
  plaintext NUL-terminated. At the next start the sink logged `read CAPA`, `read USER tier`,
  `read PASS any-value`, `Entering state TRANSACTION mailbox=tier`, `STAT`, `QUIT` and
  `Processing deletes mailbox=tier`, and no logon dialog appeared. `New-TierProfile.ps1 -Verify` now
  fails an account that polls the sink without such a password. Run it again once section 2.8b's
  identity account exists: it covers every sink account in the profile.
* **READ THE SINK'S LOG KNOWING IT IS BUFFERED.** Inbucket writes `inbucket.log` through a 4 KB
  buffer - the file grew in exactly 4,096-byte steps and held session lines back for six minutes - and
  `Install-MailSink.ps1`'s restart kills the process, losing what the buffer held. The first read
  above, 75 s into the no-password start, showed nothing at all; only the later flush told "no
  connection" apart from "not written yet". Read it after more has been logged.
* **How it was settled, with no mail anywhere** - kept as the procedure. Install the sink with `-LogLevel debug`. Build the
  tier profile and start Outlook in session 1 as usual (`Testbed/guest/Register-InteractiveTask.ps1`);
  it connects for its start-up send/receive, and a `Namespace.SendAndReceive` asks again if it does
  not. Then read `C:\OutlookAI-Sink\inbucket.log`:
    * `read USER tier`, then `read PASS...`, then `Processing deletes` with `mailbox=tier` - Outlook
      logged in holding no password. **Settled; nothing to change.**
    * the session stops after `USER` - `Client closed connection (state AUTHORIZATION)` - or never
      opens, and a window like "Internet E-mail - tier@vm.invalid" sits in session 1 - **Outlook
      prompts.** Close it; do not type into it, because a typed password is a step no rebuild repeats.
* **The storage the fix writes** - on the Outlook side, in the tier profile script, because the sink
  compares the password with nothing. [COMMUNITY: SecurityXploded's Outlook password notes for
  2002-2013, LaZagne's Outlook module, a 2022 borncity write-up placing it under the 16.0 hive]: a
  `REG_BINARY` value named `POP3 Password` in the account's subkey under
  `HKCU\Software\Microsoft\Office\16.0\Outlook\Profiles\<profile>\9375CFF0413111d3B88A00104B2A6676\<n>`,
  holding a `0x02` byte followed by a DPAPI blob (current user, no entropy) of the password as
  UTF-16LE. **The open byte-layout question is answered for one layout: the plaintext WITH a
  terminating NUL** is what produced `read PASS any-value` (a bare plaintext was not tried). On this
  build the account's other values - `POP3 Server`, `POP3 User`, `Email` - are `REG_SZ`, so there
  was no binary sibling to copy the shape from. DPAPI seals it to `vmadmin` on this guest, so it is
  written on the guest and dies with an admin password reset (`Testbed/README.md` section 4).

**Installing it.** `Testbed/MEDIA.md`, "The mail sink", has the staging and copy-in lines. On the
guest, elevated - PowerShell Direct is fine, nothing here touches COM:

```
C:\OutlookAI-Q5\Install-MailSink.ps1                                    # the plan; reads and writes nothing
C:\OutlookAI-Q5\Install-MailSink.ps1 -ExpectedSha256 <hash> -Execute    # install, start, and the whole -Verify
C:\OutlookAI-Q5\Install-MailSink.ps1 -Verify                            # again, any time
```

Then **reboot the guest and run `-Verify` once more**: it reports how many seconds after boot the
sink process started, which is the evidence that it starts WITH the guest rather than because the
installer started it. Checkpoint after that. `-Uninstall -Execute` takes everything back out.

**RUN ON `OutlookAI-Unindexed`, 2026-09-24, and it worked first time.** `-SelfTest` 104 assertions, 0
failures on the guest's Windows PowerShell 5.1; `-ExpectedSha256 <pin> -LogLevel debug -Execute` over
PowerShell Direct with Outlook closed: every check passed, `VERDICT: SINK-READY`. After a graceful
restart (Outlook quit first, then `shutdown /r /t 0`) `-Verify` again: `SINK-READY`, the sink process
started **7 s after boot**. Checkpoint `CP-08-MAIL-SINK`. `-Uninstall` has not run on a guest.

**What `-Verify` proves** is in the script's own banner, check by check. In short: the task and the
launcher are what the script writes; the process runs from the install root and owns all three
listeners on `127.0.0.1`; a message submitted over SMTP comes back over POP3 byte-intact through
every dot-stuffing case and a base64 attachment; `TOP` works; one mailbox cannot see another's mail;
numbers stay fixed after `DELE`; a `DELE` without `QUIT` loses nothing; and after a restart nothing
deleted comes back and no id is reused. It writes to and deletes from only two mailboxes of its own,
which no account reads, so it may run while Outlook is open - it then skips the restart.

**Known deviations from RFC 1939, none of which this tier trips** [SOURCE]:

* `STAT` and `LIST` report the stored size, with LF line endings, which is smaller than the CRLF
  bytes `RETR` sends. Outlook reads to the terminator.
* `RETR` and `TOP` still serve a message marked for deletion, where RFC 1939 wants `-ERR`. Outlook
  never asks.
* A single line over 64 KB ends a `RETR` with an error. Outlook's own MIME never writes one.

**Ports.** Nothing needs the well-known numbers. If `25`, `110` or `9000` is taken or inside a
Windows reserved range - Hyper-V and WinNAT do reserve ranges on a VM - `-Execute` says so and writes
nothing; pick others and carry them into the tier profile and the settings `mailSink` block, which
must agree with the script. **Create no inbound firewall rule.** Loopback traffic is not filtered,
so a listener that needs a rule is a listener bound to `0.0.0.0`, which on a test VM is an open
relay; `-Verify` fails if a rule names the sink.

### 2.8 The dummy account

Add a POP3 account in the tier profile, pointing at the sink:

* incoming POP3 `127.0.0.1:110`, outgoing SMTP `127.0.0.1:25`, encryption **None**, any
  credentials (the sink accepts anything);
* **"Deliver new messages to" must be the hub PST.** This is the failure to bet on: a POP3
  account delivers to the profile's DEFAULT store unless told otherwise, the arrival assertions
  read the hub store's Inbox, and a misrouted delivery looks exactly like a sink that is not
  working - a 180-second timeout with no diagnostic pointing anywhere useful.
* **"Leave a copy of messages on the server" OFF.** Outlook then issues `DELE`, the sink drains
  to zero after each test, and the whole class of stale-UIDL bugs becomes impossible.
* **Nothing has to be set for mail to leave at once.** `Send Mail Immediately` under
  `HKCU\Software\Microsoft\Office\16.0\Outlook\Options\Mail` was absent on the guest built on
  2026-12-30, and the tests' own mail arrived within 4 seconds. A `0` there is the documented
  cause of mail sitting in the Outbox until somebody presses F9.

Do **not** try to shorten Outlook's send/receive interval by registry. The interval lives in a
binary `.srs` file, no Microsoft-documented value for it was found, and the suite does not need
one: `LiveInboxArrival` re-issues `NameSpace.SendAndReceive(false)` while it waits.

**`Install-MailSink.ps1` proves the sink, at `-Execute` and at every `-Verify`**: a mail sent in over
SMTP comes back over POP3 byte for byte, its lines that begin with a period and its attachment
included. Nothing about it is checked by hand.

### 2.8b The identity account - a BUILD step, not a TODO

> **THE ROUTE SINCE 2026-09-27 (Q87 (a)): THE IDENTITY STORE IS MINTED, AND THE ACCOUNT DELIVERS
> INTO A REAL INBOX.** Built on `OutlookAI-Unindexed` from `CP-09-ADDIN-READY` twice - once by hand
> as the measurement, once as the script's phases - checkpoint `CP-10B-IDENTITY-REAL-INBOX` (section
> 4.1b). A PST that `AddStoreEx` creates has no Inbox (the boxes below); one Outlook MINTS as a
> profile's default store has every default folder, so the identity store is minted in a throwaway
> account-less profile and then attached:
>
> ```
> .\Add-IdentityAccount.ps1 -Phase Mint -Execute           # Outlook CLOSED; no ImportPRF pending
> <start OUTLOOK.EXE /PIM IdentityMint, ~90 s: 'Outlook Today', no dialog>
> .\Add-IdentityAccount.ps1 -Phase CaptureMint -Execute    # the one new default store: Inbox, 0 items
> .\Rename-OutlookStore.ps1 -StoreFilePath '<minted>' -DisplayName identity@vm.invalid -Execute
> <quit: Testbed/host/Restart-Guest.ps1 -VMName <guest> -Execute>
> .\Add-IdentityAccount.ps1 -Phase Import -Execute         # skip if the account exists
> <start Outlook on the tier profile>
> .\Add-OutlookPstStore.ps1 -ProfileName OutlookAI-Tier -DisplayName identity@vm.invalid `
>                           -Path '<minted>' -Execute
> .\Add-IdentityAccount.ps1 -Phase CaptureStore -Execute
> <quit: Restart-Guest.ps1 -VMName <guest> -Execute -CancelLogonPrompt>
> .\Add-IdentityAccount.ps1 -Phase Bind -Execute
> .\New-TierProfile.ps1 -StoreSinkPassword -Execute
> <start Outlook on the tier profile>
> .\Add-IdentityAccount.ps1 -Phase Verify -TrySmtpAddress
> ```
>
> `<minted>` is `C:\OutlookAI-Tier\Outlook Data File - IdentityMint.pst` on this build - Outlook's
> name for it, read off the guest by CaptureMint and recorded in `C:\OutlookAI-Tier\identity-mint.json`,
> from which CaptureStore, Bind and Verify take it. A guest whose `ImportPRF` is already pending
> (`CP-09-ADDIN-READY` on both guests) completes that import first - one start of the tier profile,
> then a quit with `-CancelLogonPrompt` - because `-Phase Mint` refuses while it is pending: the
> `/PIM` start would process it too, and that is unmeasured. What it produced, both times: the
> minted store's folder mask `0xFF`, its Inbox named, visible and designated, 14 folders and no
> item; CaptureStore from the tier profile `Inbox designated=True, EntryID 24 bytes, name 'Inbox',
> visible=True; Drafts designated`; Verify `the identity account delivers into 'Inbox' (visible=True,
> PST node id 0x8082)`, two accounts on two distinct stores, both `SmtpAddress` reads, no logon
> dialog - and the sink's log `read USER identity`, `read PASS any-value`. It leaves the mint
> profile behind, and cannot replace an `AddStoreEx` identity store that is already attached under
> the same name (the script's banner says both).
>
> **Two preconditions the indexed guest added** (section 4.2b, `CP-09C-IDENTITY-REAL-INBOX`, the same
> lines from `CP-08B`): run `Set-OutlookProgrammaticAccess.ps1 -Execute` BEFORE the route - without
> it CaptureStore's COM read met the Object Model Guard prompt about two minutes after a boot and
> blocked behind it, the phase having no deadline; and on that guest start every Outlook NOT
> elevated and run every phase that attaches through `Register-InteractiveTask.ps1 -RunLevel
> Limited` - the `/PIM` start included, as a Limited job running `Start-Process OUTLOOK.EXE /PIM
> IdentityMint`, because `Start-OutlookUnelevated.ps1` opens only a profile that exists.
>
> **The boxes below are the route as it was built on 2026-09-24, kept as the record: both guests'
> identity accounts from their `CP-10` on are bound to that PST's hidden root.**

> **BUILT BY SCRIPT, 2026-09-24, on `OutlookAI-Indexed` - checkpoint `CP-09-IDENTITY-ACCOUNT`.**
> `Testbed/guest/Add-IdentityAccount.ps1`, in four phases because they alternate between Outlook
> closed and Outlook running, and the script never starts or stops Outlook itself:
>
> ```
> .\Add-IdentityAccount.ps1 -Phase Import -Execute          # Outlook CLOSED: .prf + ImportPRF
> <start Outlook once - it imports the account at start-up and clears ImportPRF itself>
> .\Add-OutlookPstStore.ps1 -ProfileName OutlookAI-Tier -DisplayName identity@vm.invalid `
>                           -Path C:\OutlookAI-Tier\identity.pst -Execute      # Outlook RUNNING
> .\Add-IdentityAccount.ps1 -Phase CaptureStore -Execute    # Outlook RUNNING: read the store's IDs
> <restart the guest: Testbed/host/Restart-Guest.ps1 -VMName OutlookAI-Indexed -Execute -CancelLogonPrompt - never taskkill Outlook>
> .\Add-IdentityAccount.ps1 -Phase Bind -Execute            # Outlook CLOSED: bind the account
> .\Add-IdentityAccount.ps1 -Phase Verify                   # session 1, COM
> ```
>
> **What it produced, read over COM and again after a guest restart:** two POP3 accounts and two
> stores - `OutlookAI tier sink` delivering to `tier@vm.invalid` (`C:\OutlookAI-Tier\Outlook.pst`),
> `OutlookAI identity sink` delivering to its **own** `identity@vm.invalid`
> (`C:\OutlookAI-Tier\identity.pst`), each Drafts folder resolving, no store shared.
>
> **Why four phases and not one `.prf`, measured the same day:** a `.prf` creates the account
> (`OverwriteProfile=Append`, `Testbed/guest/identity-account.prf`) but Outlook binds it to the
> profile's **default** store - the tier store; a single `.prf` carrying both accounts got one
> minted store bound to both. So the identity PST is attached afterwards and the account is
> re-pointed at it by writing the two registry values in which Outlook itself records the binding
> (`Delivery Store EntryID`, `Delivery Folder EntryID`), with the exact bytes COM reports for that
> store. **That write is the one undocumented step** - the object model's `Account.DeliveryStore`
> is read-only and Microsoft documents only the GUI's *Change Folder*.
> `Docs/research/profile-automation-research.md` §4 has the full evidence.
>
> **Not done by that script, and each a step of its own** (section 4.2): the policy that lets
> `Account.SmtpAddress` be read (`Set-OutlookProgrammaticAccess.ps1`; section 8 item 23), the
> **signature** below (`Testbed/guest/Set-AccountSignature.ps1`, which puts `New Signature` = `Identity` on
> the identity ACCOUNT's own entry, `00000004`), and the settings-file declaration below
> (`Testbed/host/New-LiveTestSettings.ps1`). The rest of this section is the specification the script was
> built to.

> **BUILT AGAIN, 2026-09-24, on `OutlookAI-Unindexed` - from `CP-09-ADDIN-READY` to checkpoint
> `CP-10-IDENTITY-ACCOUNT`.** Same script, same result: two POP3 accounts, `OutlookAI tier sink`
> on `tier@vm.invalid` and `OutlookAI identity sink` on its own `identity@vm.invalid`, each Drafts
> resolving, two distinct delivery stores - read over COM, then again after Outlook's own graceful
> quit and a fresh start. Before `-Phase Bind` the identity account sat on the tier store's
> EntryID, exactly as the Q64 measurement predicts. What that run added:
>
> * **The identity account PROMPTS for its POP3 password**, like the tier account (section 2.7):
>   the start that imports it raised an `Internet Email - identity` logon dialog. The build order
>   is therefore Bind, then - Outlook still closed - `New-TierProfile.ps1 -StoreSinkPassword
>   -Execute`, which stores the password on every account that polls the sink. Proven: the next
>   start raised no dialog, and the sink's debug log shows `read USER identity`,
>   `read PASS any-value`, `STAT`.
> * **Closing Outlook for `-Phase Bind` needs no guest restart**: the graceful quit of
>   `Testbed/README.md` step 4d, after cancelling that logon dialog (IDCANCEL; nothing typed).
> * **`Account.SmtpAddress` reads** - `tier@vm.invalid` and `identity@vm.invalid`, no prompt -
>   because this guest has `Set-OutlookProgrammaticAccess.ps1` (Q80).
> * **The signature is NOT done, and the shipped tool said it was.** `Set-AccountSignature.ps1
>   -Account identity@vm.invalid -Execute` (its first run anywhere) wrote the `Identity` file set
>   and printed `Verified` - but `manage_signature` had written `New Signature` onto the identity
>   PST's **data-file** entry (subkey `00000005`, clsid `{ED475414-...}`, whose `Account Name` is
>   the store's name `identity@vm.invalid`), not onto the POP3 account (`00000004`, `Account Name`
>   `OutlookAI identity sink`). `ProfileSignatureDefaultsStore` selects every subkey whose
>   `Account Name` contains `@`, whatever its clsid, and `list_signatures` reads back from the same
>   wrong place. Two consequences: the identity account has no signature Outlook will inject, so
>   `NewDraft_BusinessAccounts_BodyAboveTheirOwnIntactHtmlSignature` is expected to fail on this
>   guest until it is fixed; and on a real machine whose PST or data file is named after its
>   address - Outlook's own default for a POP3/IMAP account - the tool can write a user's default
>   signature onto the wrong subkey and report success. The fix is a product decision, not a
>   testbed one; it is left in place on this guest so the live run shows what Outlook does with it.
>   **Fixed in the product since** (the merge "manage_signature writes to the mail account, never
>   to a data file named like an address"): on `OutlookAI-Indexed`, 2026-09-27, the fixed server
>   wrote the ACCOUNT entry and left the data-file entry alone (section 4.2). This guest's
>   checkpoints from `CP-10-IDENTITY-ACCOUNT` on still carry the misplaced value.
> * **The account's delivery FOLDER is the PST's hidden root, not an Inbox** - found at step 6
>   (section 4.1, defect 4). `identity.pst`, attached by `AddStoreEx`, has no Inbox, and
>   `GetDefaultFolder(6)` on it returns the root folder (NID `0x122`, no display name), so
>   `-Phase CaptureStore` captured that and `-Phase Bind` bound it. The same script did the same on
>   `OutlookAI-Indexed`. The draft tests are unaffected - they use the store's Drafts - but mail
>   delivered to this account lands where Outlook's folder tree does not show it. How a secondary
>   PST gets real default folders is the open question section 4.1 names.

**Add a SECOND mail account, give it its own delivery PST, and leave that PST out of
`bystanderStoreDisplayNames`.** That is the whole of the `IdentityAccount` capability: a non-hub
primary the write allowlist grants an identity draft in. Section 1.3's three-store layout is the
floor and deliberately has none - both of its non-hub stores are declared bystanders - so a
machine built only to the floor runs the two identity tests, iterates nothing, and announces that
it proved nothing. Build this and they assert instead.

**Why it is here rather than on a list for later.** The guests are being created from scratch,
where this costs minutes: one more account in the same wizard, one more PST, one more name in a
settings file. Retrofitting it into a machine that is already built is a profile edit, an Outlook
restart, a settings change and a checkpoint that no longer describes the machine. The suite
already tells the reader to do exactly this - `IdentityDraftCoverageReport` ends its announcement
with "give this machine a second mail account and leave it out of `bystanderStoreDisplayNames`" -
and this section is that instruction put where a rebuilder will act on it, instead of only where a
run mentions it afterwards.

**What it has to be, read off the two tests rather than invented.** They are
`LiveDraftTests.IdentityDrafts_BusinessAccounts_...` and
`LiveDraftOptionsTests.NewDraft_BusinessAccounts_...`, and both iterate the granted stores by
DISPLAY NAME and then hand that same string to `NewDraft` as an address:

* **A real Outlook account, not a bare PST.** The first test asserts `AccountResolved` and reads
  `SendUsingAccountSmtp` back off the saved draft, so Outlook must have an `Account` object to pin.
  Add it exactly as section 2.8 adds the dummy account - POP3 against the same sink, which is
  catch-all, so a new address needs no provisioning anywhere.
* **The store display name IS the address**, as it is for the hub. `identity@vm.invalid` is the
  obvious choice, and `.invalid` keeps it unroutable by RFC 2606. Section 8 item 2 used to gate
  this one as well; it no longer does - the `@` is accepted, measured, and that item carries the
  evidence.
* **Its own delivery store.** "Deliver new messages to" must be this account's own PST: the draft
  is asserted to land in *that account's own Drafts folder*. Not the hub's, and never a corpus -
  section 2.6 says why an account delivering into a corpus store locks the generator out of it.
* **A signature configured on the account.** The second test asserts `SignatureInjected` and then
  reads the injected HTML back, so the account needs a signature assigned for New mail in
  Outlook's own settings. It is ordinary user data on this machine and is **not** one of the
  `OutlookAI-McpTest-` signatures the suite creates and deletes; the SHA-256 signature snapshot
  requires it to come back bit-identical, which it will, because nothing in the suite writes to it.
* **Declared in `expectedStoreDisplayNames`, and named NOWHERE in `bystanderStoreDisplayNames`.**
  The first is what censuses it; the second is the entire point. A declared bystander is refused
  every write, and that refusal is what empties the identity list. This is the one store on the
  machine whose absence from the bystander list is deliberate rather than an oversight, so record
  that fact beside the settings file - the half-declared state elsewhere is a refusal precisely
  because nobody can tell those two apart by looking.

That makes the machine **four stores**: hub, corpus, bystander, identity. The tripwire's bystander
is still a separate store and still the only one the guard can decide on - the identity store is
written to, so it can never do that job.

In section 2.10's settings file the delta is one name, in one list - the watched one. The identity
store is in neither the indexed list nor the bystander list:

```
"expectedStoreDisplayNames":  [ "test@vm.invalid", "bystander@vm.invalid", "Corpus A", "identity@vm.invalid" ],
"indexedStoreDisplayNames":   [ "test@vm.invalid", "bystander@vm.invalid", "Corpus A" ],
"bystanderStoreDisplayNames": [ "bystander@vm.invalid", "Corpus A" ],
```

**The example in 2.10 is deliberately left at the three-store floor, and so is section 1.3's
table.** That floor is the shape of the committed `Testbed/live-test-settings.example.json`, which
`T1/IdentityDraftCoverageTests` reads in order to pin what a machine WITHOUT an identity account
does - it is the machine the announcement exists for. Build the fourth store; do not edit the
example to match it.

### 2.9 The seed corpus

Corpus work runs under the **no-accounts profile** (section 1.2). The generator is
`McpServer/OutlookAI.RemediationTools`, a plain `Exe`; it is not installed or aliased, so
invoke it by project path or by its built exe - on a guest `C:\OutlookAI-Q5\tools\OutlookAI.RemediationTools.exe`,
which `Testbed/host/Publish-GuestPayload.ps1` stages.

**Each guest has one corpus, with an id, a seed, an anchor and a count of its own**, recorded in
`Testbed/testbed.json` under `corpusIdConvention.assigned`, which decides where this table differs:

| Guest | `-CorpusId` | `-Seed` | `-Anchor` | `-Count` | `-Store` | `-Manifest` |
| --- | --- | --- | --- | --- | --- | --- |
| `OutlookAI-Indexed` | `vm-indexed` | 7777 | 2026-10-03 | 160000 | `Corpus A` | `C:\OutlookAI-Q5\corpus-vm-indexed.jsonl` |
| `OutlookAI-Unindexed` | `vm-unindexed` | 7777 | 2026-09-16 | 20000 | `Outlook Data File` | `C:\OutlookAI-Q5\corpus-vm-unindexed.jsonl` |

The anchor is the day the corpus was first built, by the guest's own clock. A corpus built again keeps it: the
guests' clocks stand still just after it, and a guest built from nothing is set to the same date first
(`Testbed/README.md` section 1, "The date the guests are built at").

```
:: 0. the expectation sheet. Pure - no Outlook, runnable anywhere, including the host.
dotnet run --project McpServer/OutlookAI.RemediationTools/OutlookAI.RemediationTools.csproj -- \
  corpus-plan --corpus-id vm-indexed --seed 7777 --anchor 2026-10-03 --count 160000
```

**On the guest one script runs the rest**, `Testbed/guest/Build-Corpus.ps1`: it checks the preconditions
below, then plans, probes, builds and counts. Without `-Execute` it stops after a dry run, which runs
neither probe, because both create items. The build is resumable and idempotent: it builds the ordinals the
manifest lacks. As a job in session 1, NOT elevated, or the index does not follow (section 8 item 22):

```
.\Register-InteractiveTask.ps1 -RunLevel Limited -TimeoutSeconds 28800 -TaskName OutlookAI-Corpus -Script "& 'C:\OutlookAI-Q5\Build-Corpus.ps1' -Store 'Corpus A' -CorpusId vm-indexed -Seed 7777 -Anchor 2026-10-03 -Count 160000 -Manifest C:\OutlookAI-Q5\corpus-vm-indexed.jsonl -Execute"
```

The verbs it calls can be run by hand with the same values - `corpus-probe`, `corpus-build`, and
`corpus-census`, which only reads:

```
C:\OutlookAI-Q5\tools\OutlookAI.RemediationTools.exe corpus-census \
  --store "Corpus A" --allow-store "Corpus A" \
  --corpus-id vm-indexed --seed 7777 --anchor 2026-10-03 --count 160000 \
  --manifest C:\OutlookAI-Q5\corpus-vm-indexed.jsonl
```

Before letting a build proceed, confirm in its own output that the store line and the profile
line both say accepted, that `profile accounts: 0`, and that the placement probe and the date
probe each named a **verified** rung. A build that had to be talked past either of those guards
is a build whose measurements mean something other than what they say.

**`Testbed/guest/Build-Corpus.ps1` refuses first** unless three
preconditions hold: the default profile has no **mail** account, Outlook is already running and
warm (180 s), and `ImportPRF` is not set (section 2.5a - fail-closed, and `-SkipPreflight` does not
skip it). Its preflight first met a guest on OAI-UNINDEXED on 2026-09-24, from CP-05, and refused
the correct setup: it counted every entry under the profile's account-manager key, and Outlook
lists the profile's data file and address book there too, so the account-less corpus profile
read as "2 account entries". It now counts mail accounts only. With that fixed, and
`CorpusProfile` default with Outlook up 208 s, it ran the whole of the above against that guest's
existing corpus and exited 0: both probes verified (`DraftsThenMoveWithSentFlag`,
`PropertyAccessorDates`), `Build finished: created 0, already present 20,000, failed 0`, and a
census that found every ordinal exactly once, in the folder the plan names. With the tier profile
default and Outlook closed it refused with both reasons and wrote nothing; with `ImportPRF` set it
gave the third.

**On the indexed guest the corpus is at least 160,000 items - decided 2026-09-24 (question E,
option (a), keeping the proposed minimum).** `Testbed/testbed.json` records it as
`corpusIdConvention.minimumItemCount`, and `Testbed/host/New-LiveTestSettings.ps1` refuses to render
that guest's settings while the recorded corpus is smaller. **Built 2026-10-03 (section
4.2d): 1 h 21 min at 33.0 items/s, through `PostAsNote` into a new store that is not the corpus
profile's default, with an unelevated Outlook pushing every item into the index as it went.** The
reason is the same
day's question B, option (c): every index-tier latency bound is now timed against the LARGEST
indexed store (`T2/LiveLatencyTarget`, pinned by `T1/LatencyTargetTests`), which on a guest is this
corpus - and against a 20,000-item store an idle VM meets a 2-second bound by construction, where
the maintainer's profile, which the bound was set against, holds about 160,000.

**Attach the corpus store to the tier profile while it is still EMPTY - decided the same day
(question C, option (a)).** It is built in the account-less profile and read by the tier in the
tier profile, so it is mounted in both, exactly as a population's store is (section 2.6's
addition, section 3b's order): create it in the corpus profile, attach it to the tier profile by
path with `Testbed/guest/Add-OutlookPstStore.ps1` - names byte-identical - and only THEN build.
Never the other way round: a store that already holds 160,000 items is not attached by script,
whatever made them.

**Corpus B, on the other guest, is the same command with that guest's row of the table.** It is the store
the corpus profile was made with, so there is nothing to attach, and the tier profile does not mount it.

**One corpus id per guest, and the ids are assigned, not invented at the keyboard.** `vm2` stays
reserved, although that corpus is gone - deleted with its guest, `OutlookAI-TestVM`, on
2026-10-03. The manifest is `corpus-<corpusId>.jsonl`, so `--corpus-id` and
`--manifest` change together, always: `Copy-FromGuest.ps1` collects `corpus-*.jsonl` and nothing else. `Testbed/host/Copy-FromGuest.ps1` pulls every guest's
manifest into one shared directory - on purpose, so a reused id still collides where a human can
see it - so two guests sharing an id means the second pull replaces the first's manifest, and that
manifest is the only allowlist `corpus-teardown` will delete from a real store. (`measure.jsonl`
and the logs go to a per-guest subdirectory instead; the two halves of the pull are settled
differently and `Testbed/README.md` section 3 says why.) The convention, the reasoning and the
backstop that refuses such an overwrite are in `Testbed/README.md` section 3.

**The manifest is the only thing that can tear the corpus down**, and it is also what the
freshness check reads. Copy it somewhere outside the guest. Losing it means `corpus-reindex`
and a human inspecting the result.

Budget, measured: 160,000 items are 1.77 GB of body text in a PST of 8.5 GB, 1 h 21 min of building and
about a quarter of an hour more for the two counts around it; 20,000 items are 225 MB of body text and
13 min 25 s at 24.8 items/s, where the placement rung wrote every item twice.

**Checkpoint before the build, and again after it.** The second one after the
corpus exists and before any measurement, so a measurement can be repeated against the same
population.

### 2.10 The settings files

> **ON A TEST GUEST, RENDER THIS FILE - DO NOT WRITE IT BY HAND (2026-09-24).**
> `Testbed/host/New-LiveTestSettings.ps1 -VMName <guest>` builds it on the host from the
> tokens-only `Testbed/live-test-settings.template.json` and that guest's section of
> `Testbed/testbed.json` (`liveTestSettings.<VMName>`), writes it into gitignored `.work/`, and
> prints the `Testbed/host/Copy-ToGuest.ps1` line that lands it at
> `C:\OutlookAI-Q5\src\McpServer\OutlookAI.McpServer.Tests\live-fixtures\live-test-settings.json`,
> which is where the guest builds the suite. It refuses while any value in that section is still a
> placeholder, naming each; it refuses everything the rules below forbid; and it refuses the
> documented rules the tier does not enforce itself. The one thing it cannot check from the host is
> the one that matters most - that the guest's tier profile really mounts every store it names,
> under exactly those names - which is why those values have to be read off the guest over COM.
> **That was done for `OutlookAI-Unindexed` on 2026-09-24 (section 4.1, step 8), and only there.**
> Since the same day a guest's section must also name its hub population's manifest,
> `hubPopulationManifestPath` - the renderer refuses one that does not. The renderer **never writes
> into a `live-fixtures` directory on the host**, however the path is spelled, because that is
> where the maintainer's own hand-written file lives. Everything below still describes the file,
> and is still how the maintainer's own is written.
>
> **The table below used to be stricter than the code; since 2026-09-24 (Q77) it says what the code
> does.** It said naming a store in only one of `expectedStoreDisplayNames` and
> `bystanderStoreDisplayNames` refuses the tier. It does not: a bystander left out of
> `expectedStoreDisplayNames` is still censused, because the census adds declared bystanders back in
> on purpose (`T1/TripwireBystanderStoreTests.TheCensusWatchesEveryDeclaredBystanderEvenOneNoOtherListNames`),
> and a store in `expectedStoreDisplayNames` that is not declared is inside the identity-draft grant,
> which is exactly the shape section 2.8b's identity account is meant to have. The tier refuses only
> when that leaves the count tripwire nothing it could fail on. The maintainer chose to correct the
> documents rather than tighten the loader. **The renderer still holds a guest to the stricter
> shape** - every declared bystander named in `expectedStoreDisplayNames` too - because that list is
> also what `outlook_health` and `list_accounts` read, and on a machine this project builds there is
> no reason to leave a store out of it.
>
> **And the one list that used to mean two things is two lists (Q70, 2026-09-24):**
> `expectedStoreDisplayNames` is the WATCHED list and `indexedStoreDisplayNames` the INDEXED one.
> Section 1.3 says why, and what reads which.

Create `McpServer/OutlookAI.McpServer.Tests/live-fixtures/live-test-settings.json`. It is
gitignored and must stay that way: it names real stores and this repository is public. Without
it the whole live tier refuses to start.

```json
{
  "machineProfile": "Portable",
  "testHubStoreDisplayName": "test@vm.invalid",
  "hubPopulationManifestPath": "C:\\OutlookAI-Q5\\corpus-hub-indexed.jsonl",
  "expectedStoreDisplayNames": [ "test@vm.invalid", "bystander@vm.invalid", "Corpus A" ],
  "indexedStoreDisplayNames": [ "test@vm.invalid", "bystander@vm.invalid", "Corpus A" ],
  "bystanderStoreDisplayNames": [ "bystander@vm.invalid", "Corpus A" ],
  "expectedDelegateStoreDisplayNames": [],
  "probeTerm": "invoice",
  "subjectOnlyProbe": {
    "storeDisplayName": "test@vm.invalid",
    "folderPath": "Inbox/OutlookAI-Corpus-Folder-Notices",
    "subjectTerm": "bulletin",
    "senderFragment": "noticebot"
  },
  "corpus": {
    "storeDisplayName": "Corpus A",
    "manifestPath": "C:\\OutlookAI-Q5\\corpus-vm-indexed.jsonl",
    "corpusId": "vm-indexed",
    "seed": 7777,
    "anchorUtc": "2026-10-03T00:00:00Z",
    "itemCount": 160000,
    "windowDays": [ 30, 60 ]
  },
  "mailSink": {
    "submitHost": "127.0.0.1",
    "submitPort": 25,
    "retrieveHost": "127.0.0.1",
    "retrievePort": 110
  }
}
```

| Field | What it is | Required |
| --- | --- | --- |
| `machineProfile` | `Production` or `Portable`. Absent means `Production`, so an older settings file keeps the validation it was written under. Accepted as a string or a number. | no |
| `testHubStoreDisplayName` | Display name of the store the suite may write to, exactly as Outlook shows it. Doubles as an SMTP address. | **yes** |
| `hubPopulationManifestPath` | **A test guest's field (2026-09-24).** The absolute path of the hub population's manifest, `corpus-<id>.jsonl` for the hub id `Testbed/testbed.json` assigns the guest. `Testbed/guest/Reset-HubPopulation.ps1` rebuilds the hub from it before every run, and `LiveIndexSearchTests.Staleness_SelfReportsPlausibleFrontier` reads its anchor and FAILS on a hub too old to catch a local-time frontier with, naming that script. Blank is refused; absent - the maintainer's machine, whose hub is real mail - leaves the test as it was. The renderer requires it on every guest. | on a test guest |
| `expectedStoreDisplayNames` | The **WATCHED** list: every store the tier profile mounts. The count tripwire censuses it (with the bystander and delegate lists unioned in); the identity-draft grant, `list_accounts` exactness, `outlook_health`'s reachability check and the archive-resolution test read it. Include the hub. | **yes** |
| `indexedStoreDisplayNames` | The **INDEXED** list: the stores the index-tier tests measure, in order - the hub first, the bystander second, the corpus last (section 1.3 says why the order is read). Every entry must be watched; never a delegate mailbox; must include the hub unless empty. **Absent means "the same as the watched list"**, which is what every file written before the split meant. Empty only on a `Portable` machine, and there every index test refuses rather than iterate nothing. | no |
| `bystanderStoreDisplayNames` | Stores the write allowlist must **refuse**. Declaring a store here is sufficient to have it censused - the census adds declared bystanders back in - so leaving one out of `expectedStoreDisplayNames` does not refuse the tier; name it there too all the same, because `outlook_health` and `list_accounts` read only that list, and the renderer holds a test guest to it. A corpus store the tier profile mounts belongs here, and so does the bystander. Never the hub. | no |
| `expectedDelegateStoreDisplayNames` | Delegate/shared mailboxes. Watched, never written, folder hierarchy allowed to come and go. Empty here. | no |
| `probeTerm` | A word proven to hit this machine's search index, in every indexed store and in one text attachment of the hub. On a test guest it is the generator's `CorpusPopulation.ProbeTerm`, `invoice`; empty on a guest with no index. | Production only |
| `subjectOnlyProbe` | Coordinates of a population whose term is in the subject and not the body. Four fields, all or none. On the indexed test guest it is the hub population's Notices folder, and three of the four values are generator constants (`corpus-plan --population hub` prints them); only the store - the hub - is read off the guest. Absent on a guest with no index. | Production only |
| `delegateNestedFolderProbe` | A delegate folder Outlook nests and the index publishes flat. | never |
| `corpus` | Where the measurement corpus is and what it was generated from, so the tier can prove it is still measurable. Six fields plus optional `windowDays`. | no, all or none |
| `mailSink` | Loopback submission and retrieval endpoints. **Absent is AMBIGUOUS and that is a known hazard: it means EITHER this machine has real transport OR it has none at all.** The maintainer's machine is the first case. The testbed guests were the second (decided 2026-09-15, no sink) - **corrected 2026-09-27: since the 2026-09-24 decision (Q71, section 1.4) they get a loopback sink, and a guest declares it here - `127.0.0.1` on 25 and 110, as both guests' sections of `Testbed/testbed.json` now do - once `Testbed/guest/Install-MailSink.ps1 -Verify` has reported `SINK-READY` on it.** A guest without a verified sink still leaves the block out and is still the second case, and the settings file still cannot tell the two apart - so a guest with no transport reads exactly like a machine with perfect transport. Section 1.4 has both decisions. | no, all or none |

A block that is present must be **complete**: three fields out of four reads as configured and
behaves as absent, which is the exact silence these checks exist to remove.

`windowDays` is how the machine declares which measurement windows it actually asks about. Left
empty it means all of them, including the one-day window - which forces a rebuild every day.
Name the windows your tests use. The indexed test guest names 30 and 60 days and not 7 - none of its
live tests asks its corpus a 7-day question, and declaring one made the tier refuse a week after every
rebuild (decided 2026-10-03, section 4.2d).

The same file is read by the remediation console's `audit`/`refile`/`purge`/`dedupe` verbs,
which require the hub to appear in `expectedStoreDisplayNames`. The `corpus-*` verbs do not read
it at all; they take everything on the command line.

### 2.11 Checkpoints

Every build section takes its own, and `Testbed/testbed.json` lists those in use. **The ones a runner
restores**, on every member of a pool under the same name:

| VMs | Checkpoint | Recorded in `testbed.json` |
| --- | --- | --- |
| `OutlookAI-Build`, `-Build2`, `-Build3` | `CP-04-SDK11-TEST-READY-UTC` | `buildVm.runnerBaseCheckpoint` |
| `OutlookAI-Indexed`, `-Indexed3` | `CP-24C-FROZEN-CLOCK` | `frozenClocks` |
| `OutlookAI-Unindexed`, `-Unindexed3` | `CP-18B-FROZEN-CLOCK` | `frozenClocks` |
| `OutlookAI-Exchange` | `CP-12-WINDOWS-UPDATED` | `exchangeVm.checkpoints`, the last one |

`OutlookAI-Unindexed3` holds one more, `CP-18B-OFFICE2021`, the same guest with Office LTSC 2021, which a run starts
from only when it is named (section 4.7a; `frozenClocks`, `otherCheckpoints`).

**What the two frozen checkpoints hold, and the step of `Testbed/README.md` section 1 that makes it.** They grew over
two months, and sections 4.1 to 4.5 and 4.12 are that history. A rebuild needs none of it:

| What | `CP-24C-FROZEN-CLOCK`, indexed | `CP-18B-FROZEN-CLOCK`, unindexed | Step |
| --- | --- | --- | --- |
| Windows 11 Pro, en-GB with the Dutch formats, W. Europe time, one account `vmadmin` whose password never expires | computer name `OAI-INDEXED` | `OAI-UNINDEXED` | 1 to 3a |
| Office LTSC 2024, 16.0.17932.20884, never activated, its first-run dialogs off and Outlook's own prompts answered | the same | the same | 4, 4b, 4b-ii |
| The tier profile, the default one: two POP3 accounts, and these stores in `C:\OutlookAI-Tier` | `tier@vm.invalid`, `identity@vm.invalid`, `bystander@vm.invalid`, `Corpus A` | the first three | 4c, 7 |
| The corpus profile, without an account | the same four stores and its own `Outlook Data File` | the three and its own | 4e, 8 |
| The add-in, which has run, the server and the tools of a commit | the same | the same | 5b, 6, 7c |
| The mail server on loopback, and the identity account's signature | the same | the same | 7 |
| Windows Search | every store in it | Outlook out of it, by a rule and the policy | 7b, 8c |
| The .NET SDK 11.0.100, the suite of a commit and its packages | the same | the same | 8b |
| The corpus | `vm-indexed`, 160,000 items, in `Corpus A` | `vm-unindexed`, 20,000 items, in `Outlook Data File` | 8 |
| The populations | hub 68, bystander 342, identity 8 | 56, 300, 8 | 8a, 9a |
| The clock, and time synchronisation off | 2026-10-03T17:48:32Z, the hub's anchor 22 minutes before it | 2026-10-03T14:55:50Z, 18 minutes | 3b, 9a |

A run brings its own suite, settings file, guest scripts and, with `-WithAddIn`, add-in, so the commit these were made
from does not matter to it.

**What today's checkpoints hold beside that, and nothing reads:** the leftover data file `throwaway@vm.invalid`
(section 4.5b), the .NET SDK 10.0.401, folders with earlier copies of the suite, and on the indexed guest an
older corpus of 20,000 items in the corpus profile's `Outlook Data File`. **What a rebuilt one has that these do not:**
AutoArchive is off (step 4b), and the hourly clock check is off in the checkpoint itself (step 9a) - on these the runner
switches it off after every restore (section 4.5c).

They were taken with the VM running or saved, because such a checkpoint resumes in seconds. The older ones on
`OutlookAI-Build`, on the two Outlook sources and on `OutlookAI-Exchange` are the points to build on from:
nothing restores them by itself, and a clone has none.

* **Never remove a checkpoint a runner restores before its replacement is there and named in
  `testbed.json` and in the runner**, in one commit: the runners refuse without it.
* **Hold the machine's lease** (`Testbed/host/Set-TestbedLease.ps1`) for taking, restoring or removing one.
* **Remove one with `Remove-VMSnapshot`, never by deleting an `.avhdx`.** Hyper-V then merges its disk into
  the next one: wait until the VM's status says it is done before the lease goes, and before anything starts
  it. On 2026-12-28 a merge took 9 to 23 seconds.
* **Look first whether a branch in use still names it**: `git grep` over the branches, not only over the
  checkout you stand in.

On 2026-12-28 the states from before the move to .NET 11 went, with the two clones made from them
(question 279 (a)): `CP-03-SDK-TEST-READY-UTC` on the three build VMs, `CP-22C-FROZEN-CLOCK`,
`CP-16B-FROZEN-CLOCK`, `OutlookAI-Indexed2` and `OutlookAI-Unindexed2`. Records of before that day still name
them.

---

## 3. Keeping the corpus usable

**A corpus goes quietly out of date, and this is the failure mode to understand before
anything else.** The corpus is generated against a FIXED anchor. Every test asking about "the
last N days" selects against the CLOCK. Six weeks after generation a seven-day window selects
nothing at all - and every test asking about that window still **passes**, because selecting
nothing is a valid answer about an empty window. Nothing goes red. The suite stops measuring
and keeps reporting that it measured.

Two things now prevent that.

**The check.** `corpus-verify` is pure: no Outlook, no store, runnable on the host.

```
dotnet run --project McpServer/OutlookAI.RemediationTools/OutlookAI.RemediationTools.csproj -- \
  corpus-verify --corpus-id vm-indexed --seed 7777 --anchor 2026-10-03 --count 160000 \
  --manifest <where Copy-FromGuest.ps1 put it>\corpus-vm-indexed.jsonl --window 30 --window 60
```

It derives the shift the store already carries from the manifest, counts what each window
selects now against what it selected at the anchor, and exits non-zero when any window under
test has emptied. The live tier runs the same check at fixture time from the `corpus` settings
block, fail-closed, beside the count tripwire.

**On the two Outlook guests the question has gone away while they stay frozen (Q130):** their clock stands
just after the corpus was built, so no window ever empties, and a restored checkpoint is as fresh as on the
day it was taken. What follows is for a guest that keeps real time, and for building a corpus again before a
new frozen checkpoint is made (section 4.5).

**The repair is to REBUILD, not to re-anchor. `corpus-reanchor` is retired and refuses to
run.** It prints a notice and exits non-zero before it even checks its arguments, so a typo
still gets told the command is gone rather than being quietly interpreted.

**Why it is retired, since a shift-the-dates verb sounds obviously cheaper than regenerating
40,000 items.** It destroyed a corpus. Pointed at an existing 20,000-item population it wrote
**wall-clock** dates onto every item and reported `failed 0` while doing it - so the corpus was
silently flattened to a single instant and the tool said the run was clean. It was recovered
only because a checkpoint existed. The defect was fixed and pinned by tests, but the shape of
the thing does not change: it is a write path across the whole corpus whose failure mode is
invisible, in service of an outcome a rebuild reaches with no write path at all.

**And the objection that a rebuild gives you a different population is simply false.** The plan
is a pure function of `(seed, ordinal, field)` - there is no clock anywhere in it. Same seed,
same corpus id, same count, same body text, same subjects, same recipients, same distribution.
**Only the anchor moves**, which is exactly and solely what a re-anchor was for.

So the maintenance path is:

```
:: 1. remove the old population - refuses anything without BOTH the EntryID and the ordinal tag
dotnet run --project <as above> -- corpus-teardown ... --execute

:: 2. rebuild it against today. Resumable and idempotent, as in section 2.9.
dotnet run --project <as above> -- corpus-build \
  --store "Corpus A" --allow-store "Corpus A" \
  --corpus-id vm-indexed --seed 7777 --anchor <today, by the guest's clock> --count 160000 \
  --manifest C:\OutlookAI-Q5\corpus-vm-indexed.jsonl --progress-every 250 --execute
```

**The manifest file name is `corpus-<corpusId>.jsonl` and that is not cosmetic.**
`Testbed/host/Copy-FromGuest.ps1` collects `corpus-*.jsonl`, so a manifest by any other name stays on the
guest and nobody is told. The manifest is the EntryID allowlist
`corpus-teardown` requires and the file `corpus-verify` reads, so a manifest that silently fails
to come off the guest is the worst of the available outcomes. See `Testbed/testbed.json`'s
`corpusIdConvention` for the id rules.

**Do not put the date in the file name to make it "new".** A fresh anchor is a fresh corpus, but
what distinguishes corpora is the **id**, not the date - and the id is what appears in every
subject, in the teardown match and in the comparison scope of every measurement. If you want the
old manifest kept, move it aside yourself; the rebuild writes the canonical name.

**Faster still, and the reason the checkpoints exist:** a corpus lives in its own local `.pst`,
which the store guard already proves. Deleting that file removes the population completely and
with certainty - no predicate, no allowlist, no partial run - and step 2 rebuilds it.

**On a guest that keeps real time, rebuild after every checkpoint restore.** A restored checkpoint puts the
corpus back where it was on the day it was taken, which is by definition older than today.

**A rebuild replaces every item, so the index will re-crawl Corpus A.** Let it settle before
taking an index measurement. This is the one real cost of rebuilding over shifting dates, and
it applied to re-anchoring too, which also touched every item.

**The one remaining use of the old verb** is `--diagnose-write-path`, named after the only
thing it is still good for: establishing whether date writes land on an existing item on a
given machine. It prints the retirement notice as well.

---

## 3b. Keeping the fixture populations usable

**Both guests hold the three populations of generator v2 since 2026-10-03** (sections 4.1d, 4.2c and
4.2e), and the frozen checkpoints a run restores carry them. v1 was built once, on `OutlookAI-Unindexed`
(2026-09-24, section 4.1, step 6): every build exited 1, and the four defects it found are what v2 fixes -
"What v2 changed", below. An appointment, a contact or a task saved into a PST is DATED, and Outlook will not
remove the date; what was decided about that is under "The undated items". The generator is pinned on
the host too - `T1/CorpusPopulationTests`, `T1/CorpusDefaultFolderTests`, the placement cases of
`T1/CorpusGeneratorTests`, `T1/CorpusProbeResidueCensusTests`, `T1/CorpusUndatedTableTests` and
`T1/CorpusUndatedWritePathTests`, no Outlook - and every step below that opens a store is guest-only. "What
only a guest can answer" lists what the guests answered.

**What a population is.** A small, curated, deterministic set of items the corpus generator builds
into a store the measurement corpus cannot serve: `corpus-build --population hub|bystander|identity`.
Same generator, same guards - the store allowlist, the four store facts, no account in the profile,
none of them overridable - the same `[OutlookAI-Corpus]` tag, the same manifest and the same two-key
teardown. What it adds is exactly what the corpus leaves out on purpose: senders and recipients,
attachments, conversations with more than one member, created subfolders, and every item addressed
to or sent from the store's owner, which is what lets the index find a small store at all (section
1.3).

| Population | Built into | Items | What it carries, and for whom |
| --- | --- | --- | --- |
| `hub` | the hub, `testHubStoreDisplayName` | 56 | Four conversations of four, alternating Inbox and Sent Items, whose newest member is the newest item in the store - one minute before the anchor. Sixteen received and six sent singles; six items in `Inbox/OutlookAI-Corpus-Folder-Projects`. Eleven attachments - PNG, `.ics`, `.eml` and text, and one mail carrying three - with the probe term `invoice` in one text attachment and in its parent's body. Read and unread mail. The SF-6 subject-only population: twelve items in `Inbox/OutlookAI-Corpus-Folder-Notices`, all from `Noticebot Relay <noticebot@alerts.invalid>` and nobody else, `bulletin` in every subject and in no body. **On the INDEXED guest, plus twelve undated CONTACTS, ordinals 57-68, in its Contacts folder - 68 items** (Q98 (f), below). (Generator v2 also defines twelve undated items of three kinds - four appointments, four contacts, four tasks at 57-68 - **switched off since 2026-10-03**, Q98 (a).) For the tests that read, page, cap or walk the hub; the index tests that read the first indexed store; SF-6; the attachment-kind recall; the conversation walk; the staleness frontier. |
| `bystander` | the plain bystander | 300 | Six conversations of three; 160 received and 50 sent singles spread over two years, one in eight received with an attachment; two populated subfolders, `-Projects` (40) and `-Suppliers` (32), of the folder its received mail is filed in. Every folder inside the census identity budget. **On the INDEXED guest, plus 42 undated CONTACTS, ordinals 301-342 - 342 items** (Q98 (f), below). (Generator v2 also defines 42 undated items of three kinds, fourteen each - switched off, Q98 (a).) It has no Inbox, Sent Items, Calendar, Contacts or Tasks and gets none: each folder it is built into is a visible **stand-in** under the store root - `OutlookAI-Corpus-Folder-6` and `-5`, and on the indexed guest `-10`, a contacts folder, for the contacts (`-9` and `-13` only while version 2's full set is switched on). For the count tripwire's item-by-item path and the exclude-subfolders measurement. |
| `identity` | the identity account's delivery store (section 2.8b) | 8 | Five received, three sent, all to or from its owner - so the index knows the store exists and `outlook_health` does not report it missing. Its received items go into the store's real Inbox, since the store is minted (Q87 (a), 2026-09-27). |

**The undated items (decided 2026-09-24, question A, option (a)).** The index tier sorts by
`System.Message.DateReceived DESC`, and a store-scoped search admits every item class since gap B3, so
where the provider sorts a row with NO received date decides whether such rows crowd mail out of a
`TOP n` - which is what the three `LiveOrderKeyCollationTests` measure, and on a store of dated mail
only they measured nothing (`no-undated-rows-in-sample`). Every one of them uses a kind filter that
admits every class, so appointments, contacts and tasks are what they read. **The decision named
unsent drafts too, and there are none - a deviation, with its reason:** measured on
`OutlookAI-Unindexed` the same day, a new unsent mail item's first save is filed in the profile's
DEFAULT store's Drafts, whichever store's folder created it, and a population is never built into the
default store - so a draft could only be made in one by writing into another store first, which is
the defect below. The undated kinds are never unsent, and the undated probe checks, per kind, that its
save stayed in the target store before any is built. **The deviation is accepted - decided 2026-09-27
(Q89 (a)): no drafts among the undated items, and nothing changed in the code.**

**And the three kinds turned out not to be undated in a PST** - measured on `OutlookAI-Unindexed`,
2026-09-27; "The undated kinds are dated in a PST", below, has the lines. **So they are switched off -
decided 2026-10-03 (Q98 (a)):** the populations are built without them, behind one plan parameter,
`CorpusPlanOptions.IncludeUndatedItems`, which defaults to off and which no command-line option sets.
The undated items are each population's LAST ordinals and every other item is the same either way, so
a population without them is a prefix of one with them, under the same shape key - T1 pins both, and
keeps the undated probe, the census's undated checks and their tests running on plans that switch
them on. They come back only if the measurement on the indexed guest - Q98 (f) - says it is worth it.

**It said so for CONTACTS alone - decided on the maintainer's behalf 2026-10-03 (Q98 (f); D62 of
`Docs/overnight-review-2026-10-03.md`): undated contacts, on the indexed guest only.** Measured that
night on `OutlookAI-Indexed` (section 8 item 24, Q99's `corpus-probe --undated-index-wait`): an
appointment and a task saved into a PST are indexed WITH `System.Message.DateReceived` - their creation
time - and a contact WITHOUT one (`<null>`), though the store gives all three a delivery time Outlook
will not remove. So a contact is the one undated row `LiveOrderKeyCollationTests` can have, and those
tests are `Requires=SearchIndex`: they run only on the indexed guest. Appointments and tasks stay out
there too - indexed as dated at build time, they would become the hub's newest rows, under the
frontier the staleness test reads. The plan option is `CorpusPlanOptions.IncludeUndatedContacts`,
`--undated-contacts` on the command line:

* **the same undated row counts version 2 sized, every one a contact:** the hub twelve (57-68 - every
  one a search hit, and the hub's top-100 search must stay under 100), the bystander forty-two (301-342 -
  more than the 35 rows of over-fetch room a scoped `TOP 25` has, so the widened-search guarantee can be
  told apart from luck). Fourteen, the bystander's contacts in the full set, would not be. The dated
  items are untouched - each population with them is the default plus its contacts, T1-pinned
  (digest `26D9CD68...`, and the dated half equal ordinal for ordinal);
* **IN the shape key**, as `|u:contacts` at its end - unlike `IncludeUndatedItems`: the contacts take
  the ordinals where the full set puts appointments, so neither population may be continued as the
  other. Every verb on such a manifest needs the option - teardown, census, the index wait - and is
  refused as another population without it;
* **undated in the INDEX, not the store** (`CorpusUndatedCriterion.IndexHoldsNoDate`): the write path
  does not try to remove the delivery time (a PST refuses it, measured), the undated probe requires the
  folder, the target store, the tag and the class but not the store's date, the read-back counts the
  store's delivery time instead of failing on it, and `corpus-indexed` - the index wait - says how
  many undated rows the index holds with no received date;
* **`Reset-HubPopulation.ps1` keeps what it tears down**: it reads `|u:contacts` off the manifest's
  header and passes `--undated-contacts` to every verb; a first build gives an indexed hub its contacts
  and an unindexed one none; and on a guest whose hub is indexed it refuses to `-Execute` ELEVATED -
  every Outlook start there is NOT elevated, the rebuild's own included (`-RunLevel Limited`).

On the UNINDEXED guest nothing changes: its populations are built without them, and the three tests are
deselected there (`Requires!=SearchIndex`). Where they run without undated rows - a hub built without
the option - they still print `verdict=no-undated-rows-in-sample`, `coverage: 0 ... on this machine`
and a `PROVED NOTHING:` line, which now says to rebuild with `--undated-contacts`.

**And all three kinds again - decided by the maintainer 2026-10-03 (his answer (b) to D62); how, decided on
his behalf (D126-D129 of `Docs/overnight-review-2026-10-03.md`).** The indexed guest's hub and bystander
carry version 2's full set once more, at its own ordinals and counts - the hub four appointments, four
contacts and four tasks (57-68), the bystander fourteen of each (301-342) - as
`CorpusPlanOptions.IncludeAllKinds`, `--all-kinds` on the command line, each kind given the date the index
can be held to:

* **a contact stays undated in the index**, exactly as under `--undated-contacts`: the store keeps the
  delivery time a PST gives it, nothing tries to remove it, and the index gives it no
  `System.Message.DateReceived`. The contacts are the undated rows `LiveOrderKeyCollationTests` measure;
* **an appointment and a task are DATED BY THE PLAN** - the deterministic part. Their delivery time is
  written after the first save, through the PropertyAccessor in UTC, exactly as a mail item is dated, to
  `CorpusPopulation.PlannedDeliveryUtc`: one day older than the oldest dated item the population can hold,
  one hour further back per ordinal - the hub's from 61 days back, the bystander's from 731. So under the
  index's `DateReceived DESC` they sort after all of the population's mail and before its undated
  contacts: never the frontier, never a "most recent" hit, never in a date window short of all the mail.
  **Measured before a single one was built** (section 4.2e, phase P1): the undated probe wrote
  `2026-08-03T09:32:50Z` on a throwaway appointment and task in the hub, read it back from the store, and
  the index dated both at exactly that instant 9 s after their save (`DATED AS WRITTEN`) - while their
  `System.Message.DateSent` and `System.DateModified` stayed at the save itself. So the index takes an
  appointment's and a task's `System.Message.DateReceived` from `PR_MESSAGE_DELIVERY_TIME`, which a plan
  can choose; the creation time Q98 (f) saw was only what a PST stamps into that property at the first save;
* **the build holds every one to it**: the undated probe writes the youngest planned instant on its own
  appointment and task and refuses the build unless both read it back; the build records each item
  before it judges the read-back (`RequirePlannedDeliveryTime`); the population read-back counts
  `UndatedDatedAsPlanned` and fails on a mismatch; and `corpus-indexed` is NOT complete until the index
  dates every planned appointment and task at its planned instant - so the per-run hub rebuild's index
  wait refuses a hub whose order is not the plan's;
* **IN the shape key**, `|u:all-kinds`, exclusive with both other undated options: an appointment of this
  population carries a date the full set's does not. `Testbed/guest/Reset-HubPopulation.ps1` tears a hub
  down by the marker its manifest carries and BUILDS it the decided way - all three kinds where the hub is
  indexed, none where it is not (D129) - so the next per-run rebuild moves a contacts-only hub over, and
  says so;
* **the hub's search budget is unchanged**: twelve non-mail rows, as with the twelve contacts, so the
  top-100 hub search (`Phase7LiveMcpToolShapeTests`) sees the same number of hits from them.

On the UNINDEXED guest nothing changes here either. Where the widened-search test can now contest a store
is no longer a margin either - see "the sized contest" in section 4.2e (D74).

**It costs nothing to look at one.** `corpus-plan` is pure - no Outlook, runnable on the host - and
for a hub population it also prints the values a settings file must carry:

```
dotnet run --project McpServer/OutlookAI.RemediationTools/OutlookAI.RemediationTools.csproj -- \
  corpus-plan --population hub --store tier@vm.invalid \
  --corpus-id hub-indexed --seed 8181 --anchor 2026-09-24T08:00:00Z
```

`--store` is required even here, because the store's name decides the owner every item is addressed
to. `--count` may be left out: a population's size is part of what it is, and a different number is
refused rather than building part of one.

**The ids and seeds are assigned**, in `Testbed/testbed.json` under
`corpusIdConvention.populations` - `hub-indexed` 8181, `bystander-indexed` 8282, `identity-indexed`
8383, and `hub-unindexed` / `bystander-unindexed` / `identity-unindexed` with the same seeds on the
other guest - for the same reason the corpus ids are (section 2.9): the manifest is
`corpus-<id>.jsonl`, every guest's manifest lands in one pull directory, and a manifest is the only
allowlist teardown will delete from. **The anchor is not fixed**, and for the hub that is the point;
see below.

### Building them the first time

Every store that gets a population must be mounted in BOTH profiles - built in the account-less one,
read in the tier one - and attached to its second profile **while it is still empty** (section 2.6,
the addition written out there). So the order is:

1. **In the tier profile**, after sections 2.5 and 2.8: the hub exists, minted by
   `New-TierProfile.ps1` as the profile's DEFAULT store (`C:\OutlookAI-Tier\Outlook.pst` on both
   guests - measured) and named by `Rename-OutlookStore.ps1`; it is the only population store with
   every default folder. Create the bystander here too, new and empty, with
   `Add-OutlookPstStore.ps1`. Once section 2.8b has attached the identity account's store, it is here
   as well.
2. **Switch the default to the corpus profile** (`Set-DefaultOutlookProfile.ps1`) and restart
   Outlook - gracefully, under mailbox-safety rule 7.
3. **Attach each of those stores to the corpus profile by its path, before anything is in it**:
   `Add-OutlookPstStore.ps1 -ProfileName <corpus profile> -DisplayName tier@vm.invalid -Path
   C:\OutlookAI-Tier\Outlook.pst -Execute`, and the same for the bystander and the identity store. The
   name must come back byte-identical to the one the tier profile shows; the script checks.
4. **Build each population there**, as for a corpus: `corpus-probe`, then `corpus-build` dry, then
   `corpus-build --execute`, which runs its own census. For the hub:

   ```
   dotnet run --project <as above> -- corpus-build --population hub \
     --store tier@vm.invalid --allow-store tier@vm.invalid \
     --corpus-id hub-indexed --seed 8181 --anchor <now, UTC, to the second> \
     --manifest C:\OutlookAI-Q5\corpus-hub-indexed.jsonl --execute
   ```

   Before letting it proceed, read its own output, which since v2 says more than it used to:
   * the store and profile lines accepted, `profile accounts: 0`;
   * `Cross-store residue sweep (before the probes)` - and again after them - naming any store other
     than the target in which it found this corpus's probe items. It should find none;
   * `== placement probe ==`: `target store: NOT the profile's default store` for every population
     store (in the corpus profile the default is the corpus PST), `target folder:` the store's own
     Inbox for the hub or a STAND-IN for a store without one, then one line per rung - on a
     non-default store only `PostAsNote`, the one rung measured to keep its first save there - with
     `visible=True` and `store=target`. A rung whose first save landed in another store says
     `store=OTHER` and is unusable, whatever else it achieved;
   * the date probe verified;
   * **`== enrichment probe ==` reporting sender, recipients, attachment and conversation index all
     written** - and the recipient it checks is now the store's OWNER, the one v1 left unresolved;
   * the undated probe: with the undated items switched off (Q98 (a)) it probes nothing and prints
     `Undated probe: this population carries no undated item; nothing to probe.` On the indexed guest,
     with `--undated-contacts` (Q98 (f)), one line for the contact, with `folder=True inFolder=True
     tag=True class=True inTargetStore=True` - and `undated=False tableUndated=False`, the store's own
     date, reported and not judged - then `Undated probe verified for contact: ...`. With version 2's
     full set switched on, an `== undated probe ==` block where each kind must show `inFolder=True`,
     `undated=True`, `tableUndated=True`, `inTargetStore=True`, and no `removalRefused=` - which on a
     PST no kind does (measured 2026-09-27, below).

   A population is built only where one throwaway item proved every write it depends on, with no
   override. After the build, the census reads every item back - sender, recipients (the owner
   included), attachments, conversation, and each undated item's class and missing delivery time -
   and fails the build on any difference.
5. **Switch the default back to the tier profile**, restart Outlook, and on the indexed guest let
   the indexer settle: `corpus-indexed` (the command `Testbed/guest/Reset-HubPopulation.ps1` runs)
   waits until the index holds every item of a population. `outlook_health`'s `index.perStore[]`
   must then list every store in `indexedStoreDisplayNames` with rows.

The hub's build prints the `probeTerm` and `subjectOnlyProbe` values for the settings file; three of
the four `subjectOnlyProbe` fields are generator constants that `Testbed/testbed.json` already
carries, and the fourth is the hub's own name.

### The hub is rebuilt before every run

**On a frozen guest it is not - Q130 (a), decided 2026-10-03 (section 4.5).** There the frozen
checkpoint holds the hub as it was built and every run restores it at the same instant, so the hub's
newest item is exactly as old on every run as on the first - minutes, well inside the frontier margin.
The rebuild below is how a NEW frozen checkpoint's hub is made. The frontier test still reads the
manifest and still fails on a hub older than the margin, which on a frozen guest means its clock moved.

`LiveIndexSearchTests.Staleness_SelfReportsPlausibleFrontier` asserts that the index frontier is not
in the future. On a guest whose newest item is weeks old, a product that misread local time as UTC
would still pass it; with the newest item one minute old, the same misreading puts the frontier an
hour or two in the future - the guest's UTC offset - and fails it. So the hub population is built
against **the moment the run starts**, which is why its anchor is not recorded in
`Testbed/testbed.json`: the manifest header records it, and the next rebuild reads it from there.

**The rebuild is a script step, not a paragraph - decided 2026-09-24 (question D, option (a)), the
pattern chosen for `ImportPRF`.** `Testbed/guest/Reset-HubPopulation.ps1 -Execute`, through
`Register-InteractiveTask.ps1 -TimeoutSeconds 3600`, right after a guest restart through
Testbed/host/Restart-Guest.ps1 (section 4 has the line). It reads everything from the guest's own live-test settings - the hub, the manifest
(`hubPopulationManifestPath`, whose file name is the population id) and whether the hub is indexed -
and the seed and the old anchor from the manifest's header, and then:

1. refuses a Production profile, a manifest of any other population or store, a running Outlook (it
   quits none it did not start) and a pending `ImportPRF` (it starts Outlook twice);
2. makes the account-less profile the default, starts Outlook and waits 180 s;
3. `corpus-teardown --execute` by the anchor the manifest records - the anchor is part of the shape
   key, so a teardown given today's would be refused as another population - and requires 0 left;
4. moves the torn-down manifest to `hub-history\<id>.<anchor>.jsonl` beside it, a name
   `Copy-FromGuest.ps1` never mistakes for a live manifest;
5. `corpus-build --execute` against now, to the second: every probe, the build, its census and its
   read-back, exit 0 required - then reads the new header back and requires that anchor;
6. quits the Outlook it started, under mailbox-safety rule 7 - attached through the Running Object
   Table, every Outbox proven empty by its store's folder mask, no item window open, and OUTLOOK.EXE
   the one process it started; a quit that does not complete (a modal dialog swallows `Quit()`,
   measured) stops with "`Testbed/host/Restart-Guest.ps1 -Execute`, then `-SkipRebuild`";
7. makes the tier profile the default again, starts Outlook on it NOT ELEVATED
   (`Start-OutlookUnelevated.ps1` - an elevated Outlook never feeds the index, section 8 item 22,
   and the run attaches at the user's own level), and on the indexed guest runs `corpus-indexed`
   until the index holds every item of the new population;
8. prints the newest item's instant, the minutes the frontier test has left, and this guest's
   opt-in value and `dotnet test` filter for the run (`Testbed/README.md` section 4c).

Its own Outlook, the one the build runs against in step 2, is at the task's level: the corpus tool
runs in the same task and attaches only to an Outlook at its own integrity level. **On the indexed
guest that level is NOT elevated** - run it through `Register-InteractiveTask.ps1 -RunLevel Limited`,
and it refuses to `-Execute` elevated there - because an elevated Outlook never feeds the index, and
every Outlook start on that guest is unelevated; it then starts both Outlooks directly, at its own
level. On the unindexed guest either level works. **And it builds the non-mail kinds the decision names
for the guest** (D129, 2026-10-03): the TEARDOWN takes whatever the manifest's shape key says the old hub
carried (`|u:all-kinds` → `--all-kinds`, `|u:contacts` → `--undated-contacts`), and the BUILD gives a hub
that is indexed here all three kinds (`--all-kinds`, D62 (b), above) and one that is not none - so a
contacts-only hub is moved over by its next rebuild, which says so in a note. Until 2026-10-03 it kept
what it tore down.

Teardown removes the population's items AND the folders it created, and drains Deleted Items behind
itself: a delete in a PST is a soft one that re-issues the EntryID, so teardown re-scans and deletes
again, still by both keys. **The frontier test has to run within the guest's UTC offset of the build,
less its own five-minute tolerance** - under 55 minutes in winter and 115 in summer on a `W. Europe`
guest, counting the indexer's crawl and everything the run does before it gets there. It no longer
depends on anyone remembering: the frontier test reads the manifest and FAILS, naming the script, on a
hub too old to catch a local-time frontier with.

`-SelfTest` covers every decision above (79 assertions, Windows PowerShell 5.1 and 7), and the guest
guard refuses the script on the workstation. **It has run on a guest since 2026-10-03** - on
`OutlookAI-Unindexed`, twice, every step above but the index wait, which that guest skips (section
4.1d): each teardown `0 corpus item(s) remaining`, each build 56 of 56 censused and read back, each
quit 2 s, Outlook back on the tier profile NOT elevated, and a margin of 110 minutes printed with the
opt-in and the filter. No live run has read the result yet. What the teardown leaves in Deleted Items
is section 3b's item 7.

The bystander and identity populations have no such clock: no test reads their dates, so they are
built once and left alone. A checkpoint restored from before they were built needs them built again.

### What v2 changed, after v1's first guest build

`OutlookAI-Unindexed`, 2026-09-24 (section 4.1, step 6): every v1 build exited 1. v2 answers each
fault, host-side, and each answer is a probe or a check that fails the build rather than a hope:

| v1 fault, measured | v2 |
| --- | --- |
| Every RECEIVED item carried one unresolved To row with an EMPTY address: the owner was added as `tier@vm.invalid <tier@vm.invalid>`, which Outlook's resolver refuses. The enrichment probe passed, because its item was addressed to correspondents only | A recipient whose name IS an address is added as the bare address (`CorpusCorrespondent.ToRecipientSpec`), and the enrichment probe's To row is now the store's OWNER - the case that failed |
| A PST attached with `AddStoreEx` has no Inbox and no Sent Items; `GetDefaultFolder(6)` returned its hidden root, the bystander's 172 and the identity store's 5 "Inbox" items went there, and the placement probe printed `target= landedIn=` and said VERIFIED | Every default folder is found without a creating lookup (`SpecialFolders.Resolve` and the Calendar/Contacts/Tasks designations), and returned only when it is a NAMED folder under the store's root (`CorpusFolderVisibility`). A store without one gets a visible stand-in under its root, recorded in the manifest. The placement probe refuses an invisible target |
| Failed probe rungs stranded 12 items in Corpus B's Drafts - the corpus profile's DEFAULT store, on no allowlist - because an unsent mail item's first save goes to the default store's Drafts, and the delete looked in the target | A store that is not the profile's default is probed only with `PostAsNote` (a post, created in the sent state, converted to a note) - the one rung measured to keep its first save there. v2 shipped with `InPlaceReceived` (the flags written before the first save) beside it; on `OutlookAI-Unindexed`, 2026-09-27, its first save landed in the corpus profile's default store (`store=OTHER`), so it was retired from every ladder the same day. Every first save's store is read before anything else, and an item that landed elsewhere is deleted THERE; every other store's Drafts and Deleted Items are swept of this corpus's probe items before the probes, after them, and after teardown, by the two-key rule - `ComCorpusMailbox.SweepProbeResidueOutsideTarget` |
| `GetDefaultFolder` created Drafts and Junk Email in the bystander during its build | No lookup creates a folder: the scans, the probes and the build all go through the non-creating resolver |

**The Drafts-then-Move rungs are not probed on a non-default store either, and that is measured, not
assumed.** The third stranded item of each session was the date probe's `ObjectModel` item, created
in the TARGET store's own Drafts for `DraftsThenMoveWithSentFlag`: it failed before its move and was
found in Corpus B's Drafts. So even a Drafts-created item's first save lands in the default store, and
every item those rungs built in v1 passed through Corpus B on its way.

**If no rung stays in the target store, the build refuses - there is no override.** The directions
were (a) build each population with its store as the profile's DEFAULT store - a throwaway
account-less profile per store, created with `/PIM`, which cannot be deleted without the GUI; (b)
accept a transient write into the default store for the Drafts-then-Move rungs, with the transit check
and the cross-store sweep behind it - which the maintainer's rule "a probe must never write outside its
target store" forbids as written; (c) Extended MAPI's `IMessage` creation in the target folder, which
the Dependencies rule allows but the repository chose not to rebuild on (Q67, knowledge only).
**Decided 2026-09-27 (Q88 (a)) - and not needed:** `PostAsNote` keeps its first save in the target, on
both stores probed (section 4.1a):

```
hub (its own Inbox):
  PostAsNote  target=Inbox visible=True store=target landedIn=Inbox parentMatches=True inFolderTable=True sentFlag=True usable=True
bystander (a stand-in):
  PostAsNote  target=OutlookAI-Corpus-Folder-6 visible=True store=target landedIn=OutlookAI-Corpus-Folder-6 parentMatches=True inFolderTable=True sentFlag=True usable=True
```

(a) stands as the route to take if a later probe ever refuses `PostAsNote` too; the refusal message
names it.

### The bystander keeps its shape - checked test by test

The bystander's role is the count tripwire's watched store AND the absent-arrival-folders shape
(section 1.3), so before deciding to keep it without an Inbox, every test that reads it was checked:

* **`LiveFolderScopeTests.PrimaryStore_ExcludeSubfolders_NarrowsExactly_AndCostsNothing`** takes the
  first non-hub entry of the indexed list - the bystander, by design - and walks its folder tree for
  ANY mail folder of 5 to 20,000 items with populated children. It never asks for an Inbox. v1's
  "Inbox" and its two subfolders were under the hidden root, so it could not have found them; v2's
  stand-in `OutlookAI-Corpus-Folder-6` holds 172 items with `-Projects` (40) and `-Suppliers` (32)
  under it - exactly the shape it needs. **Kept on the bystander; the test is unchanged.** Moving it to
  the hub would mean choosing a different store than the one the test is written to measure.
* **The count tripwire** censuses every mail folder of the store, stand-ins included; it needs items
  inside the identity budget, not an Inbox.
* **`LiveOrderKeyCollationTests`** read the bystander's undated rows through a store-scoped index
  query; no folder is named. (Since Q98 (a) there are none to read on a guest - above.)

No test needed the bystander's Inbox, so none was moved and none was weakened.

### The undated kinds are dated in a PST - DECIDED 2026-10-03 (Q98): (a) now, then (f)

**Decided by the maintainer 2026-10-03: (a) now, then (f).** The populations are built WITHOUT the
undated items now - `CorpusPlanOptions.IncludeUndatedItems`, off (above). (f), added to the directions
below by the decision: another agent measures on the indexed guest whether the index dates those kinds;
they come back only if that says it is worth it. The question, the guest's lines and the directions
stay below as the record.

**(f) measured the same night, and decided on the maintainer's behalf: undated CONTACTS, on the
indexed guest only** (D62; "The undated items", above, has the option and what it changes). The index
dates an appointment and a task at their creation time and leaves a contact with no
`System.Message.DateReceived`, so the indexed guest's hub carries twelve contacts and its bystander
forty-two; `OutlookAI-Indexed` was built that way the same morning, and `corpus-indexed` found every
one of the 54 in the index with no received date (section 4.2c).

**The question.** The hub's 12 and the bystander's 42 undated items exist so the three
`LiveOrderKeyCollationTests` have index rows with NO `System.Message.DateReceived` to measure (question
A (a), 2026-09-24; drafts left out, Q89 (a)). Their premise was that an appointment, a contact or a task
carries no received date. **In a PST it does, and Outlook will not take it off**, so the undated probe
refuses every kind and no population that carries undated items - the hub, the bystander - can be
built, on either guest. The identity population carries none and is not affected.

**What the guest showed** (`OutlookAI-Unindexed`, 2026-09-27, section 4.1a; the bystander, in its
stand-ins `-9`, `-10` and `-13`, printed the same three lines):

```
== undated probe ==
  appointment  folder=True inFolder=True tag=True undated=False tableUndated=False class=True inTargetStore=True removalRefused=UnauthorizedAccessException: The property "http://schemas.microsoft.com/mapi/proptag/0x0E060040" does not support this operation.
  contact      folder=True inFolder=True tag=True undated=False tableUndated=False class=True inTargetStore=True removalRefused=UnauthorizedAccessException: The property "http://schemas.microsoft.com/mapi/proptag/0x0E060040" does not support this operation.
  task         folder=True inFolder=True tag=True undated=False tableUndated=False class=True inTargetStore=True removalRefused=UnauthorizedAccessException: The property "http://schemas.microsoft.com/mapi/proptag/0x0E060040" does not support this operation.
```

* **The date is STORED, not supplied by the object model.** `undated=False` is the PropertyAccessor's
  read; `tableUndated=False` is the folder's own table, restricted by the store - it returns the item for
  `NOT ("urn:schemas:httpmail:datereceived" IS NULL)` and not for `IS NULL`. So every DASL path of the
  product sees these items as dated, and so would anything reading the message through MAPI.
* **Outlook refuses to delete it**, for all three kinds: `PropertyAccessor.DeleteProperty` on
  PR_MESSAGE_DELIVERY_TIME throws E_ACCESSDENIED.
* **What the INDEX makes of it is not known.** Whether Windows Search derives `System.Message.DateReceived`
  from that property for a calendar item, a contact or a task is item 4 below - the indexed guest only.
  `LiveOrderKeyCollationTests`' own comment says those kinds carry none; nothing here has measured it.
* Everything else held: each kind landed in its own folder of the target store, kept its tag and its
  class, and the probes left no item behind - only the bystander's four stand-ins, empty (section 4.1a).

| Direction | How | For | Against |
| --- | --- | --- | --- |
| **(a) Defer the undated items** | Build v2 without them - the hub 56 items, the bystander 300 - and keep the probe, the census check and their T1 tests, so a later route re-enables them by giving the two populations their undated kinds back | Unblocks every v2 build on both guests today; builds nothing on an unmeasured premise; the order-key tests are exactly where they were before v2 (`no-undated-rows-in-sample`), no worse | Gives up, for now, the measurement question A added them for; the population counts, digests, `UndatedRemedy`'s wording and these docs change |
| (b) Build them dated, and let the index answer | For the three kinds the probe's criterion becomes folder, tag, class and store - not "no delivery time" - and `corpus-indexed` reports per kind whether the index dates them | Keeps the items; the one reading the tests depend on, the index's, is taken on the indexed guest as a by-product; if the index leaves those kinds undated, the tests measure at last | Builds on an unverified premise - if the index dates them, 54 items give the tests nothing; the hub's newest indexed row becomes an item saved at build time, which the frontier test's reasoning never planned for; census, `corpus-indexed` and the docs change |
| (c) Remove the date through Extended MAPI | `IMAPIProp::DeleteProps` and `SaveChanges` on the saved item | Permitted by the Dependencies rule; the probe's two reads would say at once whether it held | `item.MAPIOBJECT` hands out an in-process MAPI interface and the corpus tool runs out of process, so the dependable form is a MAPI session of the tool's own (`MAPIInitialize`, `MAPILogonEx`, `OpenMsgStore`, `OpenEntry`) - the interop this repository deleted and kept as knowledge only (Q67); and whether the PST provider stamps the date again on `SaveChanges` is unknown |
| (d) Undated drafts, where the store IS the default | The Q88 (a) route - a throwaway `/PIM` profile per store - so an unsent mail's first save stays in the store; drafts become the undated rows (reopens Q89 (a)) | Outlook's own object model only; an unsent mail is the textbook row with no received date | The heaviest: a profile per store, none deletable without the GUI; the bystander would gain the full default folder set it is designed not to have; that a draft in a PST carries no delivery time is itself unmeasured |
| (e) Measure the premise first, read-only | On the maintainer's workstation: content-free COUNTS of the index's `mapi` rows by kind, with and without `System.Message.DateReceived` - no Outlook, no MAPI, no mailbox, like the three SELECTs of 2026-08-18. Exchange is believed to give every item a delivery time, calendar items and contacts included (not measured here), so undated calendar and contact rows there would mean the index does not date those kinds at all | About ten minutes; decides between (a) and (b) on evidence | A read of the workstation's index about real mail, counts only - the maintainer's to allow; and it speaks for Exchange items, not PST ones |

**Recommended: (a) now, and (e) as the follow-up that decides whether (b) is worth building.** The NULL
collation is a cost question, not a correctness one: `IndexOrderGuard` is sound under any collation by
construction (QUESTIONS.md, 2026-08-18), so nothing the product guarantees waits on it - while every v2
population and the per-run hub rebuild do. ~~Nothing is changed until this is decided; the probes refuse,
as designed, and `CP-14A-POPULATIONS-V2-PROBED` holds the probed guest.~~ Decided: (a), then (f) - the
top of this subsection.

### The identity store has no Inbox - DECIDED (a) 2026-09-27 (Q87), MEASURED AND BUILT

**Measured and built the same day on `OutlookAI-Unindexed`** (section 4.1b; checkpoint
`CP-10B-IDENTITY-REAL-INBOX`): the minted store kept its designated Inbox as a secondary store of
the tier profile - folder mask `0xFF` in both profiles - so `-Phase CaptureStore` PASSED from the
tier profile, and the identity account now delivers into `Inbox` (PST node id `0x8082`). The route
is scripted: section 2.8b, first box. What (a) was up against, and the four other directions, stay
below as the record of the decision.

**The question.** The identity account delivers into the identity PST (section 2.8b), and a delivery
store needs a real, designated Inbox - one the store's own folder mask and receive folder name, that
Outlook's tree shows, that `SpecialFolders.Resolve` finds. `identity.pst` is attached by `AddStoreEx`
and has none, so both guests bound the account to its hidden root (section 4.1, defect 4), and v1
built the identity population's received items there too. `Add-IdentityAccount.ps1 -Phase CaptureStore`
now refuses such a store, so the identity account - and the identity population, whose received items
belong in that Inbox - wait on this decision.

| Direction | How | For | Against |
| --- | --- | --- | --- |
| **(a) Mint it as a default store, then attach it** | `OUTLOOK.EXE /PIM <scratch profile>` mints a PST under `ForcePSTPath` as that profile's DEFAULT store, with every default folder - the mechanism that gave the hub its full set, measured on both guests. Rename it (`Rename-OutlookStore.ps1`), then attach it to the tier profile (`Add-OutlookPstStore.ps1`) and run CaptureStore / Bind / Verify, which now pass on a designated Inbox | Outlook's own folders, designations and receive folder; only existing, measured scripts; nothing undocumented beyond the Bind that already runs | One scratch profile left on the guest (a profile has no free delete route, section 1); the minted file name must be read off the guest; whether the designations survive the attach as a secondary store is the measurement |
| (b) Outlook's own "Change Folder" | Account Settings > Change Folder > New Folder, the only route Microsoft documents | Documented | GUI only: UIAutomation that `Dump-UiaTree.ps1` has not even classified; and whether it DESIGNATES the folder, or only binds it, is unknown |
| (c) Extended MAPI | Create the folder, `IMsgStore::SetReceiveFolder`, the IPM designations and the folder mask through `mapi32.dll` from `Add-Type` | Permitted by the Dependencies rule; complete control | The interop this repository deleted (the `IProfAdmin` IIDs were wrong, Q67 knowledge only); writes store internals nothing else writes; the most code to get wrong |
| (d) A plain folder named Inbox | `Folders.Add("Inbox", 6)` under the IPM root, and bind the account to it | Cheap, scriptable, visible | NOT designated: the store still has no Inbox to the mask, `SpecialFolders.Resolve` or the product's sweep; it fixes the symptom the tests never read and leaves the defect |
| (e) Let POP3 delivery make one | Bind the account to the store with an empty `Delivery Folder EntryID` and see what the first send/receive does | Nothing to write if it works | Unknown; the plausible outcome is delivery falling back to the default store's Inbox - the tier's - which is exactly what the identity account must not share |

**Decided 2026-09-27: (a) (Q87)**, measured before anything is written into `Add-IdentityAccount.ps1`. The
measurement, from a checkpoint before the identity account (`CP-09-ADDIN-READY` on
`OutlookAI-Unindexed`), every step in session 1 and every Outlook close a graceful quit: first
re-apply the index exclusion, which CP-09 predates - `Set-OutlookIndexingDisabled.ps1 -Execute`, then
`-Verify` must say `UNINDEXED` with reason `USER`; list `C:\OutlookAI-Tier\*.pst`;
`OUTLOOK.EXE /PIM IdentityMint`, wait 90 s, list again - the new file is the minted store; read over
COM that store's `PR_VALID_FOLDER_MASK` (Inbox bit set?) and, only if it is, its Inbox's name and parent
chain; quit; confirm the default profile is still `OutlookAI-Tier`; then section 2.8b's sequence with
`-PstPath` and `Add-OutlookPstStore.ps1 -Path` naming the minted file (renamed to
`identity@vm.invalid` first), where `-Phase CaptureStore` must now PASS - and read the mask and the
Inbox again from the tier profile, which is the question (a) turns on. **Record the store's display
name at each stage - after the mint, after the rename, after the attach** (Q92, still with the
maintainer). **Run 2026-09-27, and it passed** - section 4.1b has the lines and the names.

### What only a guest can answer

**Answered by v1's build on `OutlookAI-Unindexed`, 2026-09-24:** the store guard accepts the hub, the
bystander and the identity store in the account-less profile; sender, correspondent recipients,
attachment and conversation index all land; the store computes one conversation id per conversation;
and the four faults above. **Answered by v2's probes on the same guest, 2026-09-27 (section 4.1a):**
items 1, 2, 3 and 8. **Answered by v2's build and the first two hub rebuilds there, 2026-10-03
(section 4.1d):** item 7, and the half of item 8 the probes left. **Answered on the indexed guest the
same morning (section 4.2c):** item 6, and item 4's undated rows; **and item 5 by the 160,000-item
corpus's two-profile mount (section 4.2d).** The rest of item 4 is answered by the live tier, which passes
whole there (section 4.2f).

1. **ANSWERED: `PostAsNote` does; `InPlaceReceived` does NOT.** In a store that is not the profile's
   default, `PostAsNote` kept its first save in the target, parented it in the target folder and showed
   it in that folder's table - the hub's own Inbox and the bystander's stand-in alike (the lines are
   under "What v2 changed"). `InPlaceReceived`'s first save landed in another store -
   `InPlaceReceived  target=Inbox visible=True store=OTHER landedIn=(unknown) parentMatches=False
   inFolderTable=False sentFlag=False usable=False error=its first save landed in another store` - and
   the sweep after the probes found and deleted it there (`1 probe item(s) of 'hub-unindexed' found in
   'Outlook Data File', which is NOT the target; 1 deleted by the two-key rule`). Retired from every
   ladder the same day.
2. **ANSWERED: yes.** The enrichment probe, whose To row is the owner, on both stores:
   `sender=True recipients=True attachment=True conversationIndex=True conversationId=(computed)`.
3. **ANSWERED: they stay - and they are dated.** On the hub (its own Calendar, Contacts and Tasks) and
   the bystander (stand-ins), every kind `folder=True inFolder=True tag=True class=True
   inTargetStore=True`; but `undated=False tableUndated=False`, and Outlook refused to remove the date.
   Decided 2026-10-03, above: built without them (Q98 (a)).
4. **Does the index carry what the tests read** - `FromAddress`/`FromName`, `ToAddress` (the owner's
   now), one attachment row per attachment, a `ConversationID` shared by each conversation's members,
   and the undated rows with NO `System.Message.DateReceived`? The indexed guest only. **The last part
   ANSWERED 2026-10-03** (Q98 (f); section 8 item 24, and section 4.2c): a contact is indexed with no
   received date, an appointment and a task with one - and every one of the indexed guest's 54 built
   contacts reads back that way through `corpus-indexed`. The rest is what the index tests read, and they
   pass there (section 4.2f).
5. **Does a store mounted in two profiles give the index two scopes?** The per-store scope URL is
   `mapi16://{SID}/StoreDisplayName($Hash)/`. Corpus A has always been in the same position, so the
   answer - whatever it is - is not new to the populations. **Half answered 2026-09-27 (Q92, section
   8 item 24):** `$Hash` is computed from the store's entry ID, which for a PST holds its file path
   and nothing else that varies, and the name is the store's own, not the profile's - so one file
   mounted from the same path in two profiles should give ONE scope. Predicted from the measured
   rule; the two-profile mount itself was not made. **ANSWERED 2026-10-03: ONE scope** (section
   4.2d). On `OutlookAI-Indexed` every population store and the new 160,000-item Corpus A are mounted
   in both profiles, each built - and pushed into the index - by the corpus profile's Outlook. With the
   TIER profile's Outlook then running for over thirteen minutes, mounting all of them, the index
   still held exactly one scope per store - `Corpus A($996dc7a9)` 160,006 rows, `bystander@vm.invalid
   ($38ebfb53)` 374 - with nothing queued and the catalog idle: no second scope, no second crawl.
6. **ANSWERED 2026-10-03: no time at all, when the rebuild's Outlook is NOT elevated.** It bounds how
   soon after the rebuild the run can start, and so how much of the UTC-offset margin is left for the run
   itself. On `OutlookAI-Indexed` (section 4.2c) the rebuild ran at `-RunLevel Limited`, so its own Outlook
   pushed every item to the index as it was created: `corpus-indexed` asked once, `[0 s]`, and found all 68
   - and the same held for the first builds of all three populations (hub 68, bystander 342, identity 8,
   each complete at its first ask). The whole rebuild took about six and a half minutes - six of them its
   two 180-second Outlook warm-ups - and left 110 minutes of margin.
7. **ANSWERED: yes - and they pile up, two per rebuild.** Teardown removes a created folder with
   `Folder.Delete()`, and in a PST that MOVES the emptied folder into the store's Deleted Items. Measured
   on `OutlookAI-Unindexed`, 2026-10-03, with `corpus-folders` of the hub after each of the first two
   `Reset-HubPopulation.ps1` runs (section 4.1d). After the first:

   ```
   Deleted Items  items=0  mail
     OutlookAI-Corpus-Folder-Projects  items=0  mail  [made by the corpus tool]
     OutlookAI-Corpus-Folder-Notices  items=0  mail  [made by the corpus tool]
   ```

   After the second, the same two and `OutlookAI-Corpus-Folder-Projects (2)` and
   `OutlookAI-Corpus-Folder-Notices (2)`, also empty: Outlook renames a moved folder whose name is taken,
   so nothing collides and nothing stops them accumulating. Both teardowns printed `folders removed 2` then,
   which counted `Delete()` calls that did not throw - not folders gone from the store. The items are
   drained (`considered 112, deleted 112`: each of the 56 deleted, then deleted again from Deleted
   Items, and the hub's Deleted Items reads `items=0`); the folders are not. **Harmless to the tests**:
   the live tier's own test folders are `OutlookAI-McpTest-Folder*`, a different string that neither
   contains nor is contained in `OutlookAI-Corpus-Folder` (`ReadTestFolders` would not count these),
   the subject-only probe names its folder by path (`Inbox/OutlookAI-Corpus-Folder-Notices`), and the
   count tripwire exempts the hub. What it costs: the hub's tree grows by two folders per
   rebuild. **Settled 2026-12-28: the folders stay, and the teardown says so** - it prints `folders moved to
   Deleted Items 2` now. Since the guests' clocks are frozen (Q130) a hub is rebuilt only for a new frozen
   checkpoint, no longer before every run, and no test sees the folders. Deleting them a second time, chosen
   overnight on 2026-10-03 while every run still rebuilt the hub, was not built: it first needs a measurement of
   whether a folder of a data file keeps its EntryID when it is moved, for a pile that no longer grows.
8. **ANSWERED: a probe that makes a stand-in and a build that then refuses leave that stand-in, empty,
   in the target store.** The bystander, before its probe: `Deleted Items  items=0` and nothing else.
   After it, and after the undated probe refused: `OutlookAI-Corpus-Folder-6  items=0  mail`, `-9
   calendar`, `-10 contacts`, `-13 tasks`, every one `items=0` and `[made by the corpus tool]`, under
   the store root - and no Inbox, Drafts or Junk Email created. **And the next build adopts a stand-in by
   name - measured 2026-10-03 (section 4.1d):** on a new, empty bystander the probe made
   `OutlookAI-Corpus-Folder-6`, and the build's own placement probe and its 172 items used it - one `-6`
   in the tree afterwards, beside the `-5` the build made for the sent items.

---

## 4. Running the tier

**The run lines live in ONE place: `Testbed/README.md` section 4c.** This section keeps no copy, so
the two cannot drift. There the filter below runs on a guest through
`Testbed/guest/Register-InteractiveTask.ps1 -RunLevel Limited` - NOT elevated, because an elevated
Outlook never feeds the index (section 8 item 22) - with the per-run opt-in `OUTLOOKAI_LIVE_OPT_IN`
set to that guest's computer name inside the task's own script, and `-c Release`. The filter:

`Category=Live&Requires!=DelegateStore&Requires!=CachedExchange`

That filter IS the VM bucket, spelled out: everything live except the tests naming a capability
this machine cannot be given. There is no separate "which bucket" trait to keep in step with it -
see section 5. It is not typed anywhere either: `McpServer/OutlookAI.McpServer.Tests/T2/LiveRunFilters.cs`
derives it from the vocabulary, and `T1/LiveTierInventoryTests` fails the build if a copy of it - this
one included - stops short of the derived string. `CachedExchange` joined `DelegateStore` on
2026-10-03 (Q74 C1).

**On a FROZEN guest the run starts with the restore of its frozen checkpoint instead - decided by the
maintainer 2026-10-03 (Q130 (a); section 4.5).** Both Outlook guests are frozen once that work is
merged: time synchronisation off, every run restoring the checkpoint `Testbed/testbed.json` names
under `frozenClocks`, staging, passing `Testbed/host/Set-GuestClockFrozen.ps1 -Verify` and starting
Outlook NOT elevated on the tier profile before the suite - with no restart and no hub rebuild after the
restore (`Testbed/README.md` section 4c has the
order). The hub rebuild below is then the first step of making a NEW frozen checkpoint, not of a run;
until the merge it stays the first step of every run on the unfrozen checkpoints.

**On a test guest, every run starts with the hub rebuild - a script step, decided 2026-09-24
(question D, option (a)).** Restart the guest gracefully - Testbed/host/Restart-Guest.ps1 -VMName <guest>
-Execute, the only restart this runbook allows - then in session 1:

```
.\Register-InteractiveTask.ps1 -TimeoutSeconds 3600 -Script "& 'C:\OutlookAI-Q5\Reset-HubPopulation.ps1' -Execute"
```

`Testbed/guest/Reset-HubPopulation.ps1` tears the hub population down by the anchor its manifest
records, builds it again against now, switches back to the tier profile, and on the indexed guest
waits until the index holds all of it (section 3b has the steps and every refusal). It ends by
printing how many minutes `LiveIndexSearchTests.Staleness_SelfReportsPlausibleFrontier` has left -
the guest's UTC offset less five minutes from the newest item, 55 in a W. Europe winter - and this
guest's filter. **Start the run inside that margin.** The frontier test reads the manifest named by
`hubPopulationManifestPath` and FAILS on a hub nobody rebuilt, naming the script: skipping the step
is a red run, not a quietly weaker one. The maintainer's own machine has no such field and no such
step.

*Until 2026-10-03 a second step followed here - `Reset-ThrowawayStore.ps1`, which
recreated a throwaway data file for the created-folder proof (`T2/LiveCreatedFolderTests`). Both
were removed that day with the requirement they proved: the maintainer dropped Q85's "must report"
(section 8 item 25). A run record that names step 9a-ii predates that.*

**On `OutlookAI-Unindexed` the filter also deselects the index tier:**
`Category=Live&Requires!=DelegateStore&Requires!=CachedExchange&Requires!=SearchIndex`. That guest has no index by design
(section 1.1a), so every test carrying `Requires=SearchIndex` would refuse there, not measure. The
rebuild script prints the right filter for the guest it runs on, from whether the hub is in
`indexedStoreDisplayNames`.

**Do NOT narrow this filter to quieten a machine that lacks a capability - and specifically, do
not add `&Requires!=IdentityAccount`.** Two tests carry that trait,
`LiveDraftTests.IdentityDrafts_BusinessAccounts_...` and
`LiveDraftOptionsTests.NewDraft_BusinessAccounts_...`. On a machine with no identity account they
still run: they iterate an empty list and print `PROVED NOTHING:` naming the reason and every
store the write allowlist withheld. **That line is the only record anywhere that the identity path
is unverified on this machine.** Deselect the two tests and the line goes with them, and the run reports a clean
pass over a gap nobody is told about - which is the exact vacuous-green failure both the trait and
the announcement were added to stop, cancelling each other out.

**The trait is for a machine that HAS the account**, so such a machine can select those tests and
mean it. It is not a way to silence one that does not. A machine without the account leaves the
filter exactly as written above and reads the `PROVED NOTHING:` line in the output. Section 2.8b
is how to stop needing that line at all - by building the account, which is the only thing that
turns those two tests from an announcement into a verification.

**The maintainer's workstation runs no live test at all** since 2026-10-03 (Q116 (a)) - its profile
refuses them in `LiveTestSettings.Load` (`Testbed/README.md` section 4d). **The Exchange test VM runs
a different filter, and only that one:** read-only, Exchange-only - `Testbed/README.md` section 4e,
and section 5 below for the `Writes=Nothing` trait it rests on.

To run one class - on a test guest, inside the same interactive-task script as `Testbed/README.md`
section 4c's lines, opt-in included:

```
dotnet test <csproj> --filter "Category=Live&FullyQualifiedName~LiveTableSortProbeTests"
```

**Where each kind of run happens, since 2026-10-03 (Q94, `AGENTS.md`):** a live run on a test guest,
as above; the Exchange-only read-only subset on the Exchange test VM (section 4.4; until Q116 (a) it
ran on the maintainer's workstation, which runs no live test now); and the NON-live suite on none of
them - it runs on the build VM, through
`Testbed/host/Invoke-TestsOnBuildVm.ps1` (section 4.3).

**A filtered run is fully guarded.** It takes the census, runs the health preflight, checks
corpus freshness and sink reachability, and verifies at the end of whichever collection the
filter left last. That was not true before 2026-08-19: verification lived in one collection's
teardown, so any run that did not include that collection paid for a baseline and threw it
away.

To see the sets without running anything - `--list-tests` discovers and does not execute, so it
is safe against any mailbox:

```
dotnet test <csproj> --list-tests --filter "Category=Live"                                                       # 130
dotnet test <csproj> --list-tests --filter "Category=Live&Requires!=DelegateStore&Requires!=CachedExchange"      # 123
dotnet test <csproj> --list-tests --filter "Category=Live&(Requires=DelegateStore|Requires=CachedExchange)"      # 7
```

Treat those numbers as "what they were when this was written" - measured 2026-10-03, after Q74,
again the same day after Q96 (iv) added `LiveCreatedFolderTests` (128 and 121 before it), and once
more after the Q99 folder-name proof added `LiveFolderNameEncodingTests` (129 and 122 before it). The
traits are the authority; the counts in a document drift. `Requires!=X` means "no value of `Requires` on
this test equals X", which is what makes a multi-valued trait usable as an exclusion.

### 4.1 The unindexed guest's build-out - `OutlookAI-Unindexed`, 2026-09-24 (the live run itself: on hold)

**Why this section exists.** Until this date the live tier had never run on a test machine. This is the record of bringing `OutlookAI-Unindexed` from
`CP-05-CORPUS-B-CLEAN-UNINDEXED` to the full design, one scripted step at a time, each step proven
on the guest and checkpointed, and then running the tier there.
*(Retitled 2026-09-27: it was called "The first live-tier run on a VM", and that run never
happened - step 9 below was put on hold; the tier first ran there on 2026-10-03, section 4.1e. What the
section records is the build-out.)* Raw logs of every step were kept
outside the repository (`.work\g2-buildout\` in the main checkout).

**The build-out, step by step:**

| Step | What ran | Verdict | Checkpoint |
| --- | --- | --- | --- |
| Restart route | CP-05's saved memory carries an Object Model Guard prompt with no client left; `Application.Quit()` was ignored while it stood. Answered **Deny** by the dialog's own `WM_COMMAND` (a `BM_CLICK` was ignored), then a graceful `Quit()` - exited in 2 s | - | - |
| 1. First-run settings | `Set-OfficeFirstRunSuppressed.ps1 -Verify` (10 OK, 3 FAIL: exactly the three classic-Outlook values), `-Execute`, `-Verify` | 13 of 13, still 13 after two Outlook restarts | `CP-06-FIRSTRUN-REPAIRED` |
| 2. Programmatic access (Q80) | `Set-OutlookProgrammaticAccess.ps1`: a control `-Verify` with nothing written, `-Execute`, `-Verify` | control `PROMPTED` in 0.7 s; then `NO-PROMPT`, `SmtpAddress` in 16 ms | `CP-07-PROGRAMMATIC-ACCESS` |
| 3. Mail sink | `Install-MailSink.ps1 -LogLevel debug -Execute`, graceful restart, `-Verify`; then the password question (section 2.7) | `SINK-READY` twice, started 7 s after boot; Outlook PROMPTED and never connected, so `New-TierProfile.ps1 -StoreSinkPassword` - then `read USER tier` / `read PASS any-value` | `CP-08-MAIL-SINK` |
| 4. Add-in | `Publish-AddInPayload.ps1` on the host (`04f1029`, host unchanged), `Install-OutlookAIAddIn.ps1` `-SelfTest`, `-Verify`, `-Execute`, restart, `-Execute`; then `Set-OutlookIndexingDisabled.ps1 -Verify` | `NOT-INSTALLED`, then `ADDIN-READY` twice (tuning state 3.5 s and 3 s after the start; trust entry kept the second time); the index verify `NO-INDEXER` when its first reading fell 74 s after boot, before Windows Search's delayed start, then `UNINDEXED` on a re-run | `CP-09-ADDIN-READY` (the identity import of step 5 already pending in it) |
| 5. Identity account | `Add-IdentityAccount.ps1` Import (before CP-09), a start that imported it, `Add-OutlookPstStore.ps1` + `-Phase CaptureStore`, graceful quit, `-Phase Bind`, `New-TierProfile.ps1 -StoreSinkPassword -Execute`, start, `-Phase Verify -TrySmtpAddress`; quit, start, Verify again. Then `Set-AccountSignature.ps1 -Execute` | the import start raised the identity account's POP3 logon dialog (cancelled); after Bind + the stored password no dialog, the sink logged `read USER identity` / `read PASS any-value`; `OK` - 2 accounts, 2 distinct delivery stores, `SmtpAddress` of both read with no prompt - twice. The signature printed `Verified` and landed on the wrong subkey (section 2.8b) | `CP-10-IDENTITY-ACCOUNT` |
| 6. Fixture populations (section 3b) | In the tier profile `Add-OutlookPstStore.ps1` made `bystander@vm.invalid` (`C:\OutlookAI-Tier\bystander.pst`); all three population stores read 0 items. Default to `CorpusProfile`, the hub (`Outlook.pst`), bystander and identity PSTs attached there by path, names byte-identical. `corpus-probe --population hub`, then per population a dry run and `--execute` - `hub-unindexed` 8181, `bystander-unindexed` 8282, `identity-unindexed` 8383 (the last id is not yet in `testbed.json`; *2026-09-27: it is - added the same evening, `de3caed`, under `corpusIdConvention.populations`*), one anchor `2026-09-24T16:08:00Z` - then `corpus-census` of all three and of Corpus B. Default back to `OutlookAI-Tier` | **NOT CLEAN - every population build exited 1.** Placement census clean: 56, 300 and 8 items, each ordinal once, in the folder the manifest records. Read-back FAULTS: 42 of 56, 244 of 300 and 5 of 8 items - exactly the RECEIVED ones - carry no owner recipient. And three more defects, below. Corpus B: its own census clean (20,000), but 12 probe items now sit in its Drafts | `CP-11-POPULATIONS-BUILT-WITH-FAULTS` - evidence, not a base to build on |
| 7. SDK and suite | `Publish-LiveTierPayload.ps1` on the host (source archived from `fa90e91`; the 54-package feed reused), both archives expanded on the guest, `Install-DotnetSdk.ps1 -ExpectedSha512 <the published hash> -Execute` over PowerShell Direct; then `-Verify` from a new session | `TEST-READY` both times: the installer exited 0 after 74 s, the offline probe ran (`OUTLOOKAI-SDK-PROBE-OK 10.0.12 x64`), **2,794 tests discovered**, 17 executed and passed; 148 s end to end. The Release build baked `McpServerExePath` = `C:\OutlookAI-Q5\src\McpServer\OutlookAI.McpServer\bin\Release\net10.0-windows\OutlookAI.McpServer.exe`, and that file exists - question 12 answered by construction, as the installer's banner predicted | `CP-12-SDK-TEST-READY` |
| 8. Settings | Store names read over COM in the tier profile (three stores, the two accounts on their own stores); `OutlookAI-Unindexed`'s section of `Testbed/testbed.json` filled - watched `tier@`, `bystander@`, `identity@vm.invalid`, indexed `[]`, bystander `bystander@vm.invalid`, `corpus` null (the tier profile does not mount Corpus B), `mailSink` loopback 25/110 with a 2,000 ms connect timeout; `New-LiveTestSettings.ps1 -VMName OutlookAI-Unindexed`; the file copied to the suite's `live-fixtures` | rendered and admitted (Portable; hub `tier@vm.invalid`; identity `identity@vm.invalid` draft-and-delete only); SHA-256 `401A4BA8...5C6BF1` on host and guest alike | `CP-13-LIVE-SETTINGS` |
| 9. First live run | **ON HOLD, not started** - by instruction: the live tier's own census, `LiveOutlookTestMailer.CaptureMailFolderCensus`, calls `GetDefaultFolder` for Deleted Items and ids 19-23 on every store, and on a PST lacking one of those folders that CREATES it (step 6 above measured the same thing from the generator's side). A run now would write into the bystander PST and measure the harness. It waits for the non-creating resolver and the matching harness fix. *(2026-09-27: that fix landed the same evening - Q84, `17f9e02`: the census and the sweeps now resolve those folders without creating them. The run itself has still not happened; section 8 item 22.)* | - |

**Step 6's defects, measured on the guest, none fixed here** (the generator is outside this work's
files; each needs its owner's fix and a rebuild, and two need a decision first):

1. **The owner is never a resolved recipient.** For a store named as an address the generator makes
   the owner `Name = Address = tier@vm.invalid` and adds the recipient as the spec
   `tier@vm.invalid <tier@vm.invalid>`; Outlook's `Resolve()` refuses that string, so every received
   item carries one UNRESOLVED To row whose `Address` is empty and whose `Name` is the whole spec.
   Sent items (`Kester Wren <kester.wren@margie.invalid>`) resolve to SMTP one-offs. The enrichment
   probe passed because its throwaway item is addressed to correspondents, never to the owner.
2. **A PST attached with `AddStoreEx` has no Inbox and no Sent Items, and the generator does not
   notice.** `Store.GetDefaultFolder(olFolderInbox)` on such a PST returns the PST's non-IPM ROOT
   folder (NID `0x122`, display name empty), so the bystander's 172 Inbox items and the identity
   store's 5 sit there, invisible in Outlook's folder tree - and the bystander's two "Inbox"
   subfolders were created under that root, outside the IPM subtree. Sent Items fell back to a
   created `OutlookAI-Corpus-Folder-5` at the top of the IPM tree (bystander 56, identity 3). The
   placement probe reported `target= landedIn=` - empty names - and VERIFIED it, and the census,
   which checks the recorded folder by EntryID, calls it clean. The hub is unaffected: it is the
   tier profile's minted default store and has every default folder. Deciding how a secondary PST
   gets real default folders before anything is built into it is the open question.
3. **Failed probe rungs strand their item in the DEFAULT store's Drafts - a store not on
   `--allow-store`.** Every probe session left three items (`placement InPlaceWithSentFlag`,
   `placement InPlaceOnly`, `date ObjectModel` - exactly the three rungs that failed) in the Drafts
   of `Outlook Data File`, Corpus B, which was the account-less profile's default store and was
   named on no allowlist: 12 items from four sessions, including both hub sessions. The purge only
   scans the target store. Nothing here deletes them - mailbox-safety rule 1, and no helper covers
   it.
4. **The identity account delivers into that invisible root.** `Add-IdentityAccount.ps1 -Phase
   CaptureStore` reads the "Inbox EntryID" with `GetDefaultFolder(6)`, so on this guest - and by the
   same script on `OutlookAI-Indexed` - the account's `Delivery Folder EntryID` is the PST root
   (`...22010000`), not an Inbox. Drafts resolves, which is all section 2.8b's two tests use; mail
   delivered to the account would land where nothing shows it.

Also measured here, and the reason for the harness fix the first live run now waits for (landed
the same day - Q84, `17f9e02`):
`GetDefaultFolder` CREATES some missing special folders on such a PST. The bystander PST held only
`Deleted Items` before its build and gained `Drafts` and `Junk Email` during it - the generator's
store scan calls `GetDefaultFolder` for Drafts, Inbox, Sent Items, Junk Email, Outbox and Deleted
Items (`ScanFolderIds`) - while Inbox came back as the root and neither Outbox nor Sent Items was
created. The identity PST gained `Junk Email` the same way; its `Drafts` was already there, very
likely from `Add-IdentityAccount.ps1`'s own `GetDefaultFolder(16)` reads (CaptureStore, Verify),
which are therefore not the pure reads that script's banner calls them.

**What the build-out found, beyond the step verdicts:**

* **An Outlook started by COM (`-Embedding`) is not in the Running Object Table**, so
  `GetActiveObject` fails (`MK_E_UNAVAILABLE`) while `New-Object -ComObject Outlook.Application` from
  the same session and integrity level attaches to it. And attaching to an Outlook started as a
  PROGRAM launches a transient `OUTLOOK.EXE -Embedding` that hands off and exits within seconds.
* **A modal dialog swallows `Application.Quit()`** - measured with the guard prompt: `Quit()` returned,
  and Outlook was still up four minutes later.
* **Office LTSC 2024 does not register the VSTO runtime** Installer.iss looks for (`v4R` absent; only
  `v4` `10.0.60910`), so the add-in installer's own runtime step is load-bearing on a guest.
* **Inbucket's log is written through a 4 KB buffer** (section 2.7): read it after more has been logged.
  An SMTP session that only says `EHLO` and `QUIT` - no `MAIL`, no `RCPT`, no `DATA`, so no message
  and no mailbox - adds enough debug lines to push the buffer out; one such session was enough.
* **`manage_signature` can bind a signature to a data file** (section 2.8b): it picks the profile
  subkey by an `@` in `Account Name`, and a PST named after an address has one.

### 4.1a Populations v2 on `OutlookAI-Unindexed`, 2026-09-27 - probed, NOT built

**Why this section exists.** The first guest run of generator v2 (section 3b), from
`CP-14-EXCLUDED-BY-SCOPE-RULE` - `CP-10-IDENTITY-ACCOUNT` plus the index exclusion - on the one guest
this work owned. Every mailbox write went through the corpus tool; nothing else wrote to a store.
Raw logs: `.work\g2-populations-v2\` in the main checkout.

| Step | What ran | Verdict | Checkpoint |
| --- | --- | --- | --- |
| 1. Restore and stage | `Restore-VMSnapshot CP-14-EXCLUDED-BY-SCOPE-RULE`; the tools and server published from `8f50dda`, the settings rendered by `New-LiveTestSettings.ps1`, and `Reset-HubPopulation.ps1`, `Start-OutlookUnelevated.ps1`, `Register-InteractiveTask.ps1`, `Add-OutlookPstStore.ps1`, `Set-DefaultOutlookProfile.ps1` copied in | restored `Running`; the default profile `OutlookAI-Tier`, no Outlook, no pending `ImportPRF` | - |
| 2. Still unindexed | `Set-OutlookIndexingDisabled.ps1 -Verify` | `the service says: included=False reason=USER`; two catalog readings ten minutes apart, `mapiRows=0` both; `VERDICT: UNINDEXED` | - |
| 3. Stores | Outlook started on the tier profile; `Add-OutlookPstStore.ps1` made `bystander@vm.invalid` there (`before : Store.DisplayName='Outlook Data File'`, `after : Store.DisplayName='bystander@vm.invalid'`); `Restart-Guest.ps1 -Execute`; the default to `CorpusProfile`, Outlook started, the hub and the bystander attached by path while empty | quit in 0 s, restart 25 s; both names came back byte-identical; `corpus-folders` on each: the hub every default folder, all `items=0`; the bystander `Deleted Items` only | - |
| 4. Probes | `corpus-probe --population hub` and `--population bystander`, four tool builds (below) | placement, dates and enrichment VERIFIED on both; **undated REFUSED on both** | - |
| 5. After | `corpus-folders` of the hub, the bystander and Corpus B; `Restart-Guest.ps1 -Execute`; the state read back | hub all `items=0`; the bystander four empty stand-ins; Corpus B unchanged - `Inbox 10912`, `Sent Items 4964`, `Deleted Items 2461`, `Junk Email 1663`, `Drafts 0`, as before the probes; Outlook not running, default `CorpusProfile` | `CP-14A-POPULATIONS-V2-PROBED` |

**Four tool builds, because the guest proved three fixes necessary - each made host-side first, with
T1 tests and controls:**

1. `8f50dda`: `InPlaceReceived`'s first save landed in the corpus profile's default store
   (`store=OTHER`, and the sweep after the probes deleted it there); `PostAsNote` stayed. And every
   undated kind read back CARRYING a delivery time. **`f0c35d3`** retired `InPlaceReceived` from every
   ladder, leaving `PostAsNote` the one rung for a non-default store, and made the undated write path
   remove the delivery time after the first save.
2. `f0c35d3`: the undated probe ended the run - `FATAL: InvalidOperationException: corpus undated probe
   failed.` - with its cause dropped, and the sweep after the probes skipped. **`aa88f11`** names the
   whole inner chain on the FATAL line and runs that sweep in a `finally`, as the build and re-anchor
   already did.
3. `aa88f11`: `... <- caused by: UnauthorizedAccessException: The property
   "http://schemas.microsoft.com/mapi/proptag/0x0E060040" does not support this operation.` - the
   PropertyAccessor refuses the removal, and E_ACCESSDENIED is not in the COM-failure set the probe
   caught. **`a9e1313`** returns a refused removal instead of throwing it, reports it per kind, reads
   the date a second way - the folder's own table - and has the build record an undated item before it
   refuses one.
4. `a9e1313`: every probe ran to the end and refused cleanly; the lines are in section 3b, "The undated
   kinds are dated in a PST", which is where this run stops.

**Stopped there, as designed:** no population was built, so `CP-15-POPULATIONS-V2` was not taken, the
hub rebuild (`Reset-HubPopulation.ps1`) did not run, and the live tier did not run. Apart from the
first run's one `InPlaceReceived` item, deleted where it landed, no sweep found a probe item in any
other store - before or after the probes; the `f0c35d3` run skipped its sweep after them (the defect
`aa88f11` fixed), and the next run's sweep before them found nothing.

### 4.1b The identity store minted - `OutlookAI-Unindexed`, 2026-09-27 (Q87 (a))

**Why this section exists.** Direction (a) of section 3b, "The identity store has no Inbox": measured
first with the repository's existing scripts, then scripted into `Add-IdentityAccount.ps1` and run
again as its phases. Every step in session 1 at `RunLevel Highest`, every Outlook close
`Testbed/host/Restart-Guest.ps1 -Execute` (with `-CancelLogonPrompt` whenever the identity account's
POP3 prompt was up), every read through a repository tool. Raw logs: `.work\g2-identity-q87\` in the
main checkout.

| Step | What ran | Verdict | Checkpoint |
| --- | --- | --- | --- |
| Restore | `Restore-VMSnapshot CP-09-ADDIN-READY` | default `OutlookAI-Tier`, no Outlook, `ImportPRF` = `C:\OutlookAI-Tier\identity-account.prf` (the identity import pending since before CP-09), policy `PreventIndexingOutlook` 1, no scope rule | - |
| Restage | master `e10016a`'s guest scripts, and the tools published from it | every staged hash equal to the host's | - |
| Exclusion | `Set-OutlookIndexingDisabled.ps1 -Execute` (session 0, Outlook closed) | `before: ... included=False reason=UNKNOWNSCOPE`, the rule added, `no Outlook row in the catalog: nothing to purge`, then its own verify: `included=False reason=USER`, `mapiRows=0` twice, `VERDICT: UNINDEXED` | `CP-09B-EXCLUDED-RESTAGED` |
| Measure (by hand) | one tier start completing the import; `OUTLOOK.EXE /PIM IdentityMint`; `Add-OutlookPstStore.ps1 -ListOnly`, CaptureStore as a dry run and `corpus-folders` in the mint profile; `Rename-OutlookStore.ps1`; the attach to the tier profile; CaptureStore, Bind, `-StoreSinkPassword`, Verify | CaptureStore **PASSED from the tier profile**; Verify `OK` | not kept |
| Script | `-Phase Mint` and `-Phase CaptureMint`, the path taken from the mint record (`f33e121`) | `-SelfTest` 61/0 under 5.1 and 7 | - |
| Prove | from `CP-09B` again, as the phases: Mint (refused while the import was pending, as written), the tier start, Mint, `/PIM`, CaptureMint, rename, attach, CaptureStore, Bind, `-StoreSinkPassword`, Verify; then `Set-OutlookIndexingDisabled.ps1 -Verify` | every phase as below; `VERDICT: UNINDEXED`, reason `USER`, after the four Outlook starts of this pass | `CP-10B-IDENTITY-REAL-INBOX` |

**What the guest printed, pass 2 (pass 1 printed the same lines):**

```
-Phase Mint, the import pending:  REFUSING to prepare the mint: an ImportPRF is pending ('C:\OutlookAI-Tier\identity-account.prf') ...
-Phase Mint -Execute:             mint profile 'IdentityMint' (does not exist yet); ForcePSTPath 'C:\OutlookAI-Tier' holds 2 PST(s): Outlook Data File - CorpusProfile.pst, Outlook.pst
OUTLOOK.EXE /PIM IdentityMint:    'Outlook Today - Outlook', no dialog; default profile still 'OutlookAI-Tier'
-Phase CaptureMint -Execute:      minted store 'Outlook Data File' at C:\OutlookAI-Tier\Outlook Data File - IdentityMint.pst (profile 'IdentityMint'): mask 0xFF; Inbox designated=True, name 'Inbox', visible=True; Drafts designated; 14 folder(s) counted, 0 item(s)
Rename-OutlookStore.ps1:          current: Store.DisplayName='Outlook Data File' ... after: Store.DisplayName='identity@vm.invalid'
Add-OutlookPstStore.ps1 (tier):   before : Store.DisplayName='identity@vm.invalid' ... after : Store.DisplayName='identity@vm.invalid'
-Phase CaptureStore -Execute:     identity store: C:\OutlookAI-Tier\Outlook Data File - IdentityMint.pst (from the mint record)
                                  store 'identity@vm.invalid' at ...: StoreID 164 bytes; mask 0xFF; Inbox designated=True, EntryID 24 bytes, name 'Inbox', visible=True; Drafts designated
-Phase Bind -Execute:             before: Delivery Store EntryID = <the tier store's> ... after: bound to 'identity@vm.invalid' - both values read back byte-identical
-Phase Verify -TrySmtpAddress:    COM: the identity account delivers into 'Inbox' (visible=True, PST node id 0x8082)
                                  COM: 2 account(s), 2 distinct delivery store(s)
                                  COM: account 'OutlookAI identity sink' SmtpAddress='identity@vm.invalid'
                                  OK: 'OutlookAI identity sink' delivers to its own store 'identity@vm.invalid' ...
the sink's log:                   5:14AM DBG read USER identity / read PASS any-value
```

In the mint profile, before the rename, `corpus-folders` (pass 1) listed Inbox, Sent Items, Deleted
Items, Outbox, Drafts, Calendar, Contacts and Tasks - every one `items=0`, and Junk Email `ABSENT`.

**The display names, for Q92.** Over COM (`Store.DisplayName`): after the mint `Outlook Data File`,
after the rename `identity@vm.invalid`, after the attach `identity@vm.invalid`. The name the index
files a store under is the store's OWN `PR_DISPLAY_NAME` - its root folder's name, which is what
`Rename-OutlookStore.ps1` renames (section 8 item 24, which corrects item 22) - and that rename ran in
the mint profile, before the attach: so this store's own name is `identity@vm.invalid` from then on,
and the index should file it as `identity@vm.invalid($<hash>)`, where both guests' AddStoreEx stores
were `Outlook Data File(...)`. Unmeasured: this guest has no index. Also read, in the registry after
pass 2: the name each PROFILE keeps for the file in its service section (`PR_DISPLAY_NAME_W`) is
`identity@vm.invalid` in the tier profile and in the mint profile, and `Outlook Data File` for Corpus B
in `CorpusProfile` - which, by item 24, the index does not use.

**What is left.** The mint profile, which nothing opens again. The identity account's signature:
`CP-10B` has none, where `CP-10` had one on the wrong subkey - put back in section 4.1c. And
`OutlookAI-Indexed`, whose identity account is still the old one.

### 4.1c Signature, SDK and suite on the minted line - `OutlookAI-Unindexed`, 2026-09-27

**Why this section exists.** What the old `CP-11`/`CP-12` line had, put on the `CP-10B` line: the
identity account's signature, the .NET SDK and the suite. From `CP-10B-IDENTITY-REAL-INBOX`, master
`c46074e` staged first. No population (Q98 is open) and no live tier. Raw logs:
`.work\g2-cp11b\` in the main checkout.

| Step | What ran | Verdict |
| --- | --- | --- |
| Restage | `Publish-GuestPayload.ps1` at `c46074e`, the server and the tools expanded (the old ones kept as `server.fe65ced`, `tools.751b5dc`); master's guest scripts copied | server and tools `99.99.99.0+af56efc...`; every staged script hash equal to the host's. `Register-InteractiveTask.ps1` and `Reset-HubPopulation.ps1` were already current on this line - `CP-09B` was restaged from `e10016a` - and are unchanged since |
| 1. Signature | the account entries read from the registry; Outlook started NOT elevated (`Start-OutlookUnelevated.ps1 -Profile OutlookAI-Tier`, up in 6 s); `Set-AccountSignature.ps1 -Account identity@vm.invalid -Execute` in a `RunLevel Limited` task (Medium Mandatory Level); the entries read again; `list_accounts` and `list_signatures` asked separately, read-only; `Restart-Guest.ps1 -Execute` (its quit task picked Limited from Outlook's token) | before: every entry `New Signature=''`. `signature 'Identity' -> create`, `account: identity@vm.invalid / new message: Identity`, `Verified`. After: `New Signature='Identity'` on `00000004` (clsid `{ED475411-...}`, `OutlookAI identity sink`, `identity@vm.invalid`) and on nothing else - `00000005`, the data-file entry named `identity@vm.invalid`, still `''`; `Identity.htm` 152 B, `.rtf` 113 B, `.txt` 72 B. The separate read-back: `account 'identity@vm.invalid' newMessage='Identity'`, `account 'tier@vm.invalid' newMessage=''`. Only those four tools were called - none creates an item - and every Outbox read 0 at the quit |
| 2. SDK | `Install-DotnetSdk.ps1 -ExpectedSha512 <MEDIA.md's> -Execute`, then `-Verify` from a new session | `hash matches`, `installer exited 0` in 40 s, `wrote C:\OutlookAI-Q5\src\NuGet.config`; both runs `VERDICT: TEST-READY` - SDK 10.0.401, the probe `OUTLOOKAI-SDK-PROBE-OK 10.0.12 x64`, **3,105 tests discovered**, 17 run and passed |
| 3. Suite | `Publish-LiveTierPayload.ps1 -Ref c46074e` on the host (54 packages, 75.7 MB; the offline feed restores all five projects with every other source cleared), `Source.zip` and `NuGet.zip` expanded into `src` and `nuget-offline` - before step 2, which builds from them | 451 source files, 54 packages; the guest-built `McpServerExePath` target exists |
| 4. Index | `Set-OutlookIndexingDisabled.ps1 -Verify`, Outlook closed - after step 1's NOT elevated Outlook, the kind that registers itself where nothing excludes it | `the service says: included=False reason=USER`; `mapiRows=0 ... outlookRowsTotal=0` at both readings, ten minutes apart; `VERDICT: UNINDEXED`. The catalog itself grew from 1,397 to 3,365 items while it watched - files, none of them Outlook's |
| 5. Checkpoint | Outlook not running, default profile `OutlookAI-Tier` | `CP-11B-SIGNATURE-SDK-SUITE` |

**Order.** Step 3's archives went in before step 2 ran: `Install-DotnetSdk.ps1` writes the suite's
`NuGet.config` into `src` and builds the suite from it, so `TEST-READY` needs both there first.

**Not on this line yet, and not asked for:** the live-test settings file (`Testbed/README.md` step 9 -
the old `CP-13` had one), any population (Q98), and a live run. *(2026-10-03: the settings and the
populations are on it now - section 4.1d. The live run is not.)*

### 4.1d The populations built - `OutlookAI-Unindexed`, 2026-10-03 (Q98 (a))

**Why this section exists.** Q98 decided (a): the populations are built without their undated items
(section 3b). From `CP-11B-SIGNATURE-SDK-SUITE`, on this guest only: the three populations, the hub
rebuild, the settings, a checkpoint - and no live run, which another agent runs. The tools were
published from this work's branch - master `eb0c4d5` plus the Q98 switch (`5193367`) and the Corpus B
record (`05fe8d1`), because master alone did not have the switch yet. Every mailbox write went through
the corpus tool; every Outlook close was a graceful quit (`Restart-Guest.ps1 -Execute`, or the hub
rebuild's own); every step that starts or drives Outlook ran in session 1. Raw logs:
`.work\g2-cp12b\` in the main checkout.

| Step | What ran | Verdict |
| --- | --- | --- |
| Restore and restage | `Restore-VMSnapshot CP-11B-SIGNATURE-SDK-SUITE` (the VM was Off, so the restore left it Saved and `Start-VM` resumed it); `Publish-GuestPayload.ps1` at `05fe8d1` on the host and only the tools expanded on the guest - the old ones kept as `tools.af56efc`, the server left at `c46074e`'s; the branch's 17 guest files copied (scripts, `.prf` templates, `SearchCrawlScope.cs`) | tools `99.99.99.0+c2568171867b04d1c0f2dfd7e0357ca48e8d237e`; the eight scripts this run calls hash the same on the guest as on the host (`Reset-HubPopulation.ps1` `52445BBBFC8255AB`, `Register-InteractiveTask.ps1` `82B07836611D97E3`, ...) |
| 1. The bystander | Outlook on the tier profile; `Add-OutlookPstStore.ps1 -ProfileName OutlookAI-Tier -DisplayName bystander@vm.invalid -Path C:\OutlookAI-Tier\bystander.pst -Execute`, then `-ListOnly` | `before : Store.DisplayName='Outlook Data File'`, `after : Store.DisplayName='bystander@vm.invalid'`; the tier profile holds 3 stores - `tier@vm.invalid` (`Outlook.pst`), `identity@vm.invalid` (`Outlook Data File - IdentityMint.pst`), `bystander@vm.invalid` (`bystander.pst`) - and 2 accounts |
| 2. The corpus profile | `Restart-Guest.ps1 -Execute`; `Set-DefaultOutlookProfile.ps1 -Name CorpusProfile -Execute`; Outlook started (elevated, as the corpus tool is), 180 s; the three stores attached by path while empty; `corpus-folders` of all four | every name byte-identical; hub every default folder, all `items=0`; the bystander `Deleted Items` only; the identity store every default folder but Junk Email, all `items=0`; Corpus B `Inbox 10912`, `Sent Items 4964`, `Deleted Items 2461`, `Junk Email 1663`, `Drafts 0` |
| 3. Hub | `corpus-probe`, `corpus-build` dry, `--execute` - `hub-unindexed` 8181, anchor `2026-10-03T01:16:19Z` | below |
| 4. Bystander | the same - `bystander-unindexed` 8282, anchor `2026-10-03T01:17:22Z` | below |
| 5. Identity | the same - `identity-unindexed` 8383, anchor `2026-10-03T01:18:26Z`, into the store's real Inbox | below |
| 6. After the builds | `corpus-folders` of all four | hub `Inbox 24` (`-Projects 6`, `-Notices 12`), `Sent Items 14`, `Deleted Items 0`; bystander `OutlookAI-Corpus-Folder-6 172` (`-Projects 40`, `-Suppliers 32`), `-5 56`, `Deleted Items 0`, still no Inbox, Drafts or Junk Email; identity `Inbox 5`, `Sent Items 3`; Corpus B unchanged, `Drafts 0` |
| 7. Settings | `New-LiveTestSettings.ps1 -VMName OutlookAI-Unindexed` on the host; `Copy-ToGuest.ps1` with the line it printed | rendered and admitted - Portable, hub `tier@vm.invalid`, 3 watched, bystander `bystander@vm.invalid`, no index, no corpus, the sink on loopback; SHA-256 `7AC0A324AAAD8117501AA908997B66A0BA9D2B77B3ABCC75D82AD84A8A32186D` on host and guest alike |
| 8. Hub rebuild | `Restart-Guest.ps1 -Execute`; `Reset-HubPopulation.ps1 -SelfTest` (Windows PowerShell 5.1.26100 - the guest has no PowerShell 7), the dry run, then `-Execute` through `Register-InteractiveTask.ps1 -TimeoutSeconds 3600` | `79 assertion(s), 0 failure(s)`; the dry run's plan sheet `items : 56` and the command lines; `-Execute` below |
| 9. Item 7 | `Restart-Guest.ps1 -Execute`, the corpus profile, `corpus-folders` of all four; the restart, `Reset-HubPopulation.ps1 -Execute` a SECOND time, and the same again | section 3b, item 7: two emptied folders in the hub's Deleted Items after the first rebuild, four after the second; bystander, identity store and Corpus B unchanged both times |
| 10. State | `Restart-Guest.ps1 -Execute`; `Set-DefaultOutlookProfile.ps1 -Name OutlookAI-Tier -Execute`; the state read; `Set-OutlookIndexingDisabled.ps1 -Verify`, Outlook closed - after the two rebuilds' NOT elevated Outlooks, the kind that registers itself where nothing excludes it; then this section's banner-only edit of `Reset-HubPopulation.ps1` copied in | `outlook processes: 0`, `ImportPRF: ''`, `DefaultProfile: 'OutlookAI-Tier'`; `the service says: included=False reason=USER`, `mapiRows=0 ... outlookRowsTotal=0` at both readings, ten minutes apart, `VERDICT: UNINDEXED`; the copied script's SHA-256 the same on guest and host (`2754193F...`) |

**What each build printed** - the probes and the build of every population in one run, the same lines
for all three but the target folder and the counts:

```
Cross-store residue sweep (before the probes): no probe item of 'hub-unindexed' in any other store.
  target folder: 'Inbox' - the store's own Inbox
  PostAsNote                   target=Inbox visible=True store=target landedIn=Inbox parentMatches=True inFolderTable=True sentFlag=True usable=True
Date fidelity: VERIFIED via PropertyAccessorDates. Received dates drive DASL selection.
  sender=True recipients=True attachment=True conversationIndex=True conversationId=(computed)
Undated probe: this population carries no undated item; nothing to probe.
Cross-store residue sweep (after the probes): no probe item of 'hub-unindexed' in any other store.
  undated items         : none - switched off since 2026-10-03 (Q98 (a)): in a PST these kinds are dated, and Outlook will not remove it
Build finished: created 56, already present 0, failed 0, 40,286 body bytes in 00:00:02 (20.9 items/s).
Census: 56 item(s) found for 56 planned; per folder found/planned: Sent Items=14/14, Inbox=24/24, Inbox/OutlookAI-Corpus-Folder-Projects=6/6, Inbox/OutlookAI-Corpus-Folder-Notices=12/12. Every ordinal exists exactly once, in the folder the plan names.
Population read-back: 56 of 56 item(s) read; 4 of 4 conversation(s) grouped by the store under one id. Every item carries the sender, recipients, attachments and conversation the plan names.

bystander:
  target folder: 'OutlookAI-Corpus-Folder-6' - a STAND-IN: the store has no visible Inbox of its own, and keeps none
Build finished: created 300, already present 0, failed 0, 260,041 body bytes in 00:00:13 (22.2 items/s).
Census: 300 item(s) found for 300 planned; per folder found/planned: Sent Items=56/56, Inbox=172/172, Inbox/OutlookAI-Corpus-Folder-Projects=40/40, Inbox/OutlookAI-Corpus-Folder-Suppliers=32/32. Every ordinal exists exactly once, in the folder the plan names.
Population read-back: 300 of 300 item(s) read; 6 of 6 conversation(s) grouped by the store under one id. ...

identity:
  target folder: 'Inbox' - the store's own Inbox
Build finished: created 8, already present 0, failed 0, 5,501 body bytes in 00:00:00 (21.1 items/s).
Census: 8 item(s) found for 8 planned; per folder found/planned: Sent Items=3/3, Inbox=5/5. Every ordinal exists exactly once, in the folder the plan names.
Population read-back: 8 of 8 item(s) read; 0 of 0 conversation(s) grouped by the store under one id. ...
```

Every probe and build exited 0, and no sweep - before the probes, after them, or after a teardown -
found a probe item in any other store. The bystander's census labels its folders by the plan's names
(`Inbox=172/172`); the items are in the stand-ins `corpus-folders` lists. The manifests:
`corpus-hub-unindexed.jsonl` 59 lines (header, 56 items, 2 folders), `corpus-bystander-unindexed.jsonl`
305 (header, 300 items, 4 folders - `-6`, `-5` and the two subfolders), `corpus-identity-unindexed.jsonl`
9 (header and 8 items: the store has every folder its population needs).

**The hub rebuild's first run** (the second printed the same lines, with anchor `2026-10-03T01:43:20Z`):

```
Manifest records 56 item(s) and 2 created folder(s).
Teardown: considered 112, deleted 112, refused by rule 0, already gone 0, failed 0, folders removed 2.
Post-teardown scan finds 0 corpus item(s) remaining (expected 0).
Cross-store residue sweep (teardown): no probe item of 'hub-unindexed' in any other store.
  torn-down manifest kept as C:\OutlookAI-Q5\hub-history\hub-unindexed.20261003T011619Z.jsonl
=== corpus-build ... --anchor 2026-10-03T01:29:52Z ... --execute
Build finished: created 56, already present 0, failed 0, 40,286 body bytes in 00:00:02 (21.4 items/s).
Census: 56 item(s) found for 56 planned; ... Every ordinal exists exactly once, in the folder the plan names.
Population read-back: 56 of 56 item(s) read; 4 of 4 conversation(s) grouped by the store under one id. ...
=== quitting the Outlook this script started (pid 1440), under mailbox-safety rule 7
  not in the Running Object Table - attached through the class factory
  profile 'CorpusProfile', item windows open: 0
  OUTLOOK.EXE left 2s after the Quit.
OK: OUTLOOK.EXE pid 544 in session 1, NOT elevated, profile 'OutlookAI-Tier'. Left running - close it with Testbed/host/Restart-Guest.ps1.
Hub population 'hub-unindexed' in 'tier@vm.invalid' is anchored 2026-10-03T01:29:52Z; its newest item is 2026-10-03T01:28:52Z.
The frontier test can catch a local-time misreading until 2026-10-03T03:23:52Z - 110 min from now (115 min on this guest's UTC offset of 02:00:00). START THE RUN NOW, by Testbed/README.md section 4c, with:
  the opt-in   $env:OUTLOOKAI_LIVE_OPT_IN = 'OAI-UNINDEXED'
  the filter   --filter "Category=Live&Requires!=DelegateStore&Requires!=CachedExchange&Requires!=SearchIndex"
```

(Shown as the script prints it since Q74. The guest's copy that night predated Q74 and printed the
same filter without `Requires!=CachedExchange`, which Q74 added a few hours later.)

**Why it ran twice.** Section 3b's item 7 asked what the teardown leaves in the hub's Deleted Items; the
first run answered "two emptied folders", and only a second could say whether a second pair collides,
fails or piles up. It piles up. The checkpoint therefore holds the hub as the SECOND rebuild left it -
anchor `2026-10-03T01:43:20Z`, four empty corpus folders in its Deleted Items, both torn-down manifests
in `hub-history\`. A run from the checkpoint starts with a third rebuild in any case.

| Checkpoint | State |
| --- | --- |
| `CP-12B-POPULATIONS-V2` (parent `CP-11B-SIGNATURE-SDK-SUITE`; taken with the guest running, 2026-10-03 04:04 local) | Outlook not running; default profile `OutlookAI-Tier`; no `ImportPRF`; `UNINDEXED`, reason `USER`; the three populations built; the hub at anchor `2026-10-03T01:43:20Z` (manifest SHA-256 `86141A7E...`), the bystander at `01:17:22Z`, the identity store at `01:18:26Z`; Corpus B untouched (manifest SHA-256 `B7373BA0...`, 20,001 lines); the live-test settings staged; the tools from `05fe8d1`, the server and the suite still `c46074e`'s from `CP-11B` |

**For the run, which is not part of this:** the suite on the guest is `c46074e`'s, staged at `CP-11B`.
It predates the Q98 switch, and master has changed several live test files since; re-stage it from
master before the run (`Testbed/README.md` step 8b). The one live check that reads the hub
population's plan - the frontier test's `LiveHubPopulationFreshness` - judges the newest DATED item,
which is the same with or without the undated items, so the old suite would not misread this hub.

### 4.1e The live tier's first runs - `OutlookAI-Unindexed`, 2026-10-03

**Why this section exists.** The first time the VM bucket ran end to end anywhere (section 9 said
nobody had). From `CP-12B-POPULATIONS-V2` (section 4.1d), on this guest only, by the route section 4
and `Testbed/README.md` section 4c give: `Restart-Guest.ps1 -Execute`, the hub rebuild
(`Reset-HubPopulation.ps1 -Execute`, default level), from run 2 the throwaway data file
(`Reset-ThrowawayStore.ps1 -Execute`, `-RunLevel Limited` - merged from master that morning), then
the suite through `Register-InteractiveTask.ps1 -RunLevel Limited` with `OUTLOOKAI_LIVE_OPT_IN =
'OAI-UNINDEXED'` set inside the task's script and
`dotnet test ... -c Release --filter "Category=Live&Requires!=DelegateStore&Requires!=CachedExchange&Requires!=SearchIndex"`,
plus a TRX logger, the console logger at `detailed` and `--diag`; the results came back through
`Copy-FromGuest.ps1`. Every fix went in on the host first with T1 tests, proven on the build VM
(`Invoke-TestsOnBuildVm.ps1`: 3,478 of 3,478 and every self-test at `9ba6ba3`, `8167927` and `cdee8db`), and before runs 2 to 5
the guest was restored to `CP-12B` and restaged from the new commit (`Publish-GuestPayload.ps1`,
`Publish-LiveTierPayload.ps1`, `Install-DotnetSdk.ps1 -Execute`, `-Verify`: TEST-READY each time), the
settings re-rendered once for the throwaway key (SHA-256 `43A77749...`). Raw logs, TRX files and
console captures: `.work\g2-live-green\` in worktree `agent-a634a99d582147265`.

| Run | Revision | Total | Passed | Failed | Skipped | Suite time |
| --- | --- | --- | --- | --- | --- | --- |
| 1 | `0a7fc7d` (master) | 80 | 66 | 14 | 0 | 17.6 min |
| 2 | `a042129` (fixes F1-F7, F9; master `b9b8dc2` merged) | 80 | 77 | 3 | 0 | 7.1 min |
| 3 | `9ba6ba3` (F10; F9's change reverted) | 80 | 78 | 2 | 0 | 7.3 min |
| 4 | `8167927` (F8 second attempt) | 80 | 77 | 3 | 0 | 7.1 min |
| 5 | `cdee8db` (F8 third attempt) | 80 | 78 | 2 | 0 | 7.2 min |
| 6 | `f0cc4a2` (this branch + master `60140e4` merged) | 80 | 72 | 8 | 0 | 7.1 min |
| 7 | `f0cc4a2` again, no restore | 80 | 71 | 9 | 0 | 6.7 min |
| 8 | master `60140e4` alone, for isolation | 81 | 67 | 14 | 0 | 14.3 min |

**Runs 6 to 8: merging master `60140e4` made OUTLOOK.EXE crash.** With master's twenty newer commits
merged in (`f0cc4a2`, kept on branch `a634-merge-21bbdfd-outlook-crash`; the non-live suite passed it,
3,513 of 3,513), Outlook crashed in the Phase-4 collection in both runs - the guest's Application log:
`Faulting application name: OUTLOOK.EXE, version: 16.0.17932.20996 ... Faulting module name: ntdll.dll
... Exception code: 0xc0000005 Fault offset: 0x0000000000078cad`, and every Phase-4 test after it failed
with `RPC_S_SERVER_UNAVAILABLE`. Run 6 crashed just after `LiveDraftTests.IdentityDrafts` passed, run 7
inside its `new_draft` into `identity@vm.invalid`; that test took 7.4 s and 4.5 s there against 0.28 to
0.38 s in every other run. Neither half crashes alone: this branch before the merge ran four times
without it (runs 2 to 5), and master alone (run 8, from a separate worktree, restored `CP-12B`) ran
`IdentityDrafts` in 0.28 s with no crash and no `APPCRASH` - its 14 failures are run 1's kinds again,
F1 to F10, which confirms each of those diagnoses a second time. So the crash comes from the
two together, and the branch tip was put back to `992b718`, the last state the guest ran clean; the
merge needed that interaction found before it landed: next.

**The crash, found (same day, later runs; every one from `CP-12B`, restaged).**

| Run | Revision | Total | Passed | Failed | Outlook |
| --- | --- | --- | --- | --- | --- |
| E1 | `f0cc4a2` + timing diagnostics, `LiveDraftTests` only | 5 | 5 | 0 | no crash |
| E2 | the same, whole filter | 80 | 69 | 11 | crashed (`IdentityDrafts`) |
| E3 | without the true-root read (`8a8911c`) | 80 | 51 | 29 | crashed, `OLMAPI32.DLL` `0x2e411` (`NewDraft_WithAttachments`) |
| E4b | without the snapshot's `PR_CONVERSATION_INDEX_TRACKING` read | 80 | 76 | 4 | no crash |
| 9 | `6efac8d` - master `b474562` merged, tracking read removed (`53f38f1`) | 80 | 54 | 26 | crashed, `OLMAPI32.DLL` `0x2e411` |
| 10 | `992b718` - the branch alone, a control | 80 | 78 | 2 | no crash |
| 11b | `e57ab60` - merged, after the host's restart | 80 | 72 | 8 | crashed, `OUTLOOK.EXE` `0x1571e5` |
| 13 | `db110c6` - merged, COM child objects released (`1b33e0c`) | 80 | 79 | 1 | no crash |

E4b's one clean run made the tracking read look like the trigger, and `53f38f1` took it out; run 9
crashed anyway, so it was not. The control (run 10, the branch alone, after the host had been
restarted) made it five clean runs of five without master and six crashes in seven with it - and
master's whole product delta since `b9b8dc2` (`64927cf`, Q96's follow-ups) adds no COM call on any
path that succeeds: it was compared line by line, and the hub rebuild's logs were identical. **What
differs between two builds whose COM calls are identical is when the .NET garbage collector runs**, and
three things in this process were left for it to release: the `Column` that `Table.Columns.Add`
returns (the scan's and the sweep's date columns, and the tripwire census's - which runs first, on 30
folders), the `Bookmark` that `Bookmarks.Add` returns in the compose paths (and a `bm.Parent` document
reference), and the `Attachment` that `Attachments.Add` returns in the test mailer - each released,
whenever a collection happened, after the table, the document or the mail it belongs to was gone,
inside Outlook. The faults moved with every run (`ntdll.dll`, `OLMAPI32.DLL`, `OUTLOOK.EXE` itself),
which is what a damaged heap looks like. `1b33e0c` holds and releases every one of them and
`T1/ComChildObjectReleaseTests` pins it from the sources. **Run 13 was the first merged run without a
crash**, and the next two were clean too:

| Run | Revision | Total | Passed | Failed | Outlook | Suite time |
| --- | --- | --- | --- | --- | --- | --- |
| 13 | `db110c6` | 80 | 79 | 1 (D49, before its decision) | no crash | 7.9 min |
| 18 | `a2f92a5` | 80 | 80 | 0 | no crash | 7.5 min |
| 19 | `bd3bcbe` (`8919eee` + this record) | 80 | 80 | 0 | no crash | 7.2 min |

Three clean merged runs of three after `1b33e0c`, against six crashes in seven before it. The mechanism
is inferred from that and from the code - no crash dump was taken (no debugger on the guests, by the
dependency rule) - so it is the strongest available reading, not an observed one. In between, D49
was found and decided (F9 below) with Explorer-only probes and a ninety-second subset run (the
show-me tests plus `LiveDisconnectRecoveryTests`, no hub rebuild) that reproduced the full suite's
failure where five probe designs had not. **`CP-13B-LIVE-GREEN` was taken** right after run 18
(16:49 local, a standard checkpoint, parent `CP-12B-POPULATIONS-V2`): `a2f92a5` staged, the hub as
that run left it, Outlook not running. Run 19 ran from `CP-12B` as every run does.

**Every run, the guards.** The sink probe answered from run 2 on (`[sink] submission 127.0.0.1:25 and
retrieval 127.0.0.1:110 both answering` - run 1 never armed it, F1). The count tripwire's baseline:
`3 stores, 30 mail folders, identified 11 folder(s)/308 item(s)` - the bystander's 300 items read item by
item in 4 folders, the identity store's 8 in 7; its post-run census: `0 failure(s), 1 note(s)`, the note
the hub's `Archive` folder the move tests make (`folder newly enumerated`). `post-suite: 0 tagged
artifacts (incl. Archive), 0 test folders` from run 2 on; no fixture clean-up failed, so the signature
snapshots of the Phase-4 and signature-management fixtures held. **Run 1 did not end clean:** two
tagged move seeds stayed in the hub's `Archive` (the sweeps could not find a PST's Archive folder, F2)
and one tagged send round-trip stayed undelivered in the sink; the restore to `CP-12B` before run 2
removed both. One `PROVED NOTHING` line every run, the same one:
`OutlookAvailabilityLiveTests.ATransientOutlookState_AnswersFastAndCarriesRetryGuidance` - "the
retry-guidance check iterated nothing - this machine has no a transient Outlook state (starting, not
responding or unavailable) for list_accounts to report".

**What failed, and what each was.**

| # | Failing test(s) | Cause | Kind | Fix |
| --- | --- | --- | --- | --- |
| F1 | `LiveSweepScopeTests.ControlledCorpus`, `LiveDraftOptionsTests.ForwardDraft`, `Phase5LiveMcpToolShapeTests.SendTool` | the sink probe, the Outbox check and the corpus freshness check were armed only by `LivePhase1Fixture`, which this guest's filter never selects - so no arrival wait nudged Outlook, and the sink's log shows the POP3 fetch closing before the SMTP submission was stored; two of the three waited through private, non-nudging copies of the wait | harness | `d0f153d` - armed in `LiveStoreCountTripwire.EnsureBaseline`, every sender waits through `LiveInboxArrival` |
| F2 | `LiveMoveArchiveTests.MoveChain`, `MoveArchiveLiveMcpToolTests`, `LiveFolderScopeTests` x2 (and run 1's two left-behind seeds) | a PST's Archive folder, made by `GetDefaultFolder(39)`, is designated in block `0x800F` of the Inbox's `PR_ADDITIONAL_REN_ENTRYIDS_EX` - undocumented, measured byte for byte - and not in `PR_IPM_ARCHIVE_ENTRYID` | product | `3f50c16` |
| F3 | `LiveResumableScanTests.APagedScan` | Q11 measured: a `Table` column added by its explicit name reports LOCAL time, by its namespace reference UTC; the scan read both as UTC, so its cursor sat one offset late and re-admitted ordinal 24 | product | `7016f76` |
| F4 | `LiveExhaustiveSearchTests.Exhaustive_FolderBounded` | asked for "exactly that folder" without `IncludeSubfolders=false`: 3 folders scanned, 42 hits against 24 | test | `64b57b5` - asks for the folder alone, and checks the default against the subtree's own ground truth |
| F5 | `LiveSweepCacheTests.RapidSearches` | the sweep cache is keyed on the index frontier, so with no indexed mail it never hits - by design (`T1/SweepCacheKeyTests`) | test trait | `64b57b5` - `Requires=SearchIndex`. The cache and both tests are gone since 2026-12-28 |
| F6 | `OutlookHealthLiveToolShapeTests.CarriesTheFreshnessBlock` | required advice whenever the index is reachable; a reachable index with no mail is reported as a problem | test | `64b57b5` |
| F7 | `LiveUpdateDiscardTests.DiscardDraft` | a PST keeps a draft's EntryID across the soft delete (run 2: `parent='Deleted Items', re-located id is the same id`); the re-locate scan excluded the old id | product | `c124684` |
| F8 | `LiveDraftOptionsTests.DerivedDrafts` | the renamed reply's ConversationId differs from the seed's and the plain reply's. Measured in E4b (`T2/ConversationIdHashes`): it is MD5 over the upper-cased KEPT topic in UTF-16LE - not a hash of the new subject - while the seed's and the plain reply's are their index header's GUID; `PR_CONVERSATION_ID` refuses a write | product, decided | three attempts were taken out again first (`9ba6ba3`, `00c9f0f`, `cdee8db`). DECIDED (coordinator, on the maintainer's behalf; `QUESTIONS.md`): the same-id promise is Exchange's; elsewhere the test holds the renamed reply - and now the renamed forward - to the kept topic's hash, and the subject hint says so (`4598928`). Passed from run 13 on |
| F9 | `LiveDisconnectRecoveryTests` | "D49 regression: Outlook exited when its last window closed". Two causes, measured with Explorer-only probes and a 90-second subset run: Office 2024's `Explorers.Add` on the folder the hidden lifetime pin shows hands back THE PIN, so the promotion displayed it (`explorers=1`); and Office 2024 raises `Application.Quit` when the user closes the last visible window, so a session that started Outlook drops and closes its pin as it leaves (two scratch builds: without the Quit sink the test passed, with only the first fix it failed) | product, Office LTSC 2024; decided | `4f2bbde` - the show-me path never returns an Explorer that already existed (`T1/ShowMeExplorerPinTests`); DECIDED for the Quit (`QUESTIONS.md`): keep honouring it - it is what lets the user's own Exit end an Outlook OutlookAI started - and `a2f92a5` holds the test to exactly that: an exit passes only if the promoting session started Outlook, two Explorers stood before the close and the quit event, not a process exit, ended the session; the reattach must still work. The earlier attempt (`90aea47`) stays reverted |
| F11 | (none - the hub rebuild before run 11, and E4's first attempt) | `corpus-teardown` finished cleanly, then the move of its manifest into `hub-history\` met "being used by another process"; the run stopped with the hub torn down | test bed | `51de56c` - the move is retried for up to 60 s on a sharing or lock violation only |
| F12 | `LiveDisconnectRecoveryTests`, step 3b (first reached in a D49-only run) | the degraded-search check needs index results to fall back to; with no catalog the search failed with `0x80041820` | test | `5fa8e72` - the step goes through `LivePopulationCoverage.Require` over the indexed stores: `PROVED NOTHING` here, refused on a Production profile, unchanged where the hub is indexed |
| F10 | `LiveCreatedFolderTests` (run 2, its first run anywhere) | the Drafts folder a reply made in the throwaway data file is designated in `PR_IPM_DRAFTS_ENTRYID` on the store's TRUE root folder (NID `0x122`, the parent of the IPM subtree) and nowhere the lookup read | product | `8a8911c` - passed in run 3 |

**Section 8 item 25, the created-folder proof's first runs.** `Reset-ThrowawayStore.ps1 -Execute`,
every run: `verify : 1 store(s) named 'throwaway@vm.invalid', file
C:\OutlookAI-Tier\Throwaway\throwaway-<stamp>.pst, Drafts designation NotFound, top-level folders [Deleted
Items]`, and `detach : none` - each run started from `CP-12B`, which has no throwaway. Run 3's four lines:
`before: 'throwaway@vm.invalid' Drafts=DefaultFolderAbsent`, `reply_draft: store='throwaway@vm.invalid'
folder='Drafts' createdFolders=[throwaway@vm.invalid/Drafts]`, `after: the non-creating lookup sees
Drafts='Drafts'`, `discard_draft: discarded=True to='Deleted Items' createdFolders=[]`. Run 2's `after:`
line was `DefaultFolderAbsent` - Q85's open question answered: Outlook designates a Drafts folder it
makes in a data file with no Inbox on that file's true root folder (F10). A read-only probe after run 2
found the throwaway's Drafts and Deleted Items empty and nothing tagged in it. **The second run's
detach**, read after run 5 without a restore (Outlook first started on the tier profile with
`Start-OutlookUnelevated.ps1`, because the suite's lifecycle tests end with Outlook closed and the
script refuses to start one): `detach : 'throwaway@vm.invalid' <- ...\throwaway-20261003T081352Z.pst`,
`attach : ...\throwaway-20261003T082322Z.pst`, the same `verify` line, then `delete :
...\throwaway-20261003T081352Z.pst` - the freshly started Outlook did not hold the old file, so it went.

**What stayed red.** Nothing, from run 18 on. F8 and F9 were decided rather than loosened - each
test now holds its store kind or its Office build to what was measured, and says so in its output -
and two checks print `PROVED NOTHING` every run on this guest, by design: the retry-guidance check
(no transient Outlook state to report) and D49's step 3b (no index to degrade to). Q74 C3's PST half
(`ShortDecodedId_OpensAsTheItemItself_OnAPstStore`) carries `Requires=SearchIndex`, so this guest's
filter never selects it. Q101's Inspector/Outbox ordering in `LiveDisconnectRecoveryTests` never bit:
every run read `no inspectors, outbox empty` before it closed the parked window.

### 4.1f The guest clock with time synchronisation off - `OutlookAI-Unindexed`, 2026-10-03 (Q130, measured only)

**Why this section exists.** Q108 (`Docs/overnight-review-2026-10-03.md`) asks whether freezing an
Outlook guest's clock - Hyper-V time synchronisation off, every run from a checkpoint - would stop the
test data ever going stale. This is what the guest's clock actually does, measured from the host over
PowerShell Direct (guest UTC minus host UTC, the host's reading at the midpoint of the call). Nothing was
left changed: every step began and ended on `CP-13B-LIVE-GREEN` with time sync back ON, the one
temporary checkpoint (`CP-TEMP-CLOCK-PROBE-a24876cb`) was deleted, and the guest was saved with its 20
checkpoints. No Outlook was started and no store opened. Raw logs: `.work\g1-d62\logs\` of the agent
worktree `a24876cb`, phases `p4g2b` and `p4b`.

| Step | Guest clock | Reading |
| --- | --- | --- |
| `CP-13B-LIVE-GREEN` restored, time sync ON (its own setting) | agrees with the host | skew 0.2 s at the first answer, 3 s after the restore; 0.1 s 20 s later |
| Time sync OFF, `Set-Date` 10:00Z | stays where it was put | skew -25,443 s, unchanged 90 s later; `w32tm /query /source`: "the service has not been started" - nothing else sets the clock on this guest |
| Saved 90 s, resumed | stopped while saved | lost 94.9 s against the host |
| Checkpoint taken with time sync OFF; restored twice, 60 s apart | **the same instant every restore** | 1.7 s and 1.8 s before the checkpoint's instant; time sync still OFF after each restore - the setting travels with the checkpoint |
| `CP-13B-LIVE-GREEN` restored after that | back to the host's time | time sync ON again (that checkpoint's own setting); skew 0.1 s |
| COLD boot (graceful `Stop-VM`, `Start-VM`) from the time-sync-OFF checkpoint | host time plus the offset the guest last WROTE | before: skew -25,702 s (the restored instant); after: -25,445 s - the `Set-Date` offset, not the restored instant |
| OS restart through `Testbed/host/Restart-Guest.ps1`, time sync OFF, no restore before it | keeps the offset it had | moved by -2.2 s; the restart script proved the restart by the later boot time as usual |
| Clock set to 2026-08-01, then signatures checked | - | Authenticode of `dotnet.exe` and of the staged SDK installer `Valid`; `dotnet nuget verify --all` of `Microsoft.Extensions.Logging.Abstractions 10.0.10` exit 0, only the offline revocation warnings |

**What it means for Q108 (a).** A checkpoint taken with time sync off starts every run at the same instant,
and saving or resuming does not move it - the mechanism (a) needs is real. Two rules come with it: a run
must not restart or cold-boot the guest after the restore (both leave the frozen instant - the restart case
after a restore inferred from the cold boot, not measured), and the build VM can never be frozen (its runner
requires the host's clock within 2 s). Not measured: installing a freshly built add-in on a frozen guest,
and MSBuild with files the host dated after the guest's clock. *Both measured since, and the restart after
a restore too - section 4.5.*

### 4.2 The indexed guest's build-out - `OutlookAI-Indexed`, 2026-09-24 and 2026-09-27

**Why this section exists.** The same build-out as section 4.1, on the guest that must stay
INDEXED: from `CP-10-INDEXED` (20,048 Outlook rows over three stores, the catalog IDLE), one step
at a time, each checkpointed, with `Set-OutlookIndexingDisabled.ps1 -Verify -SettleMinutes 1
-MinimumOutlookRows 20000` after every step that started Outlook or installed something. No
population was built and the live tier did not run: both wait on the generator and harness fixes.
*(2026-09-27: both have landed - the harness's on 2026-09-24 (Q84, `17f9e02`), generator v2 and its
guest fixes by 2026-09-27 (section 4.1a). Section 4.2b's rebuild ran neither a population nor the
tier. **2026-10-03: the populations - with undated contacts, Q98 (f) - and this guest's settings are
built, section 4.2c; the live run is not.**)*
Raw logs: `.work\g1-buildout\` in the main checkout.

**Every COM caller ran at Outlook's own integrity level.** Outlook on this guest is started NOT
elevated (`Testbed/guest/Start-OutlookUnelevated.ps1`), because only that Outlook feeds the index
(section 8 item 22). An elevated caller cannot attach to it, and `Register-InteractiveTask.ps1`
still registered only `RunLevel Highest` in the tree these steps ran from, so the steps that talk
to Outlook - `Set-OutlookProgrammaticAccess.ps1 -Verify`, `Set-AccountSignature.ps1`, the product's
read-back - ran in a one-shot `RunLevel Limited` interactive task, a scratch helper (both tokens
read integrity 0x2000). Closing Outlook was `Testbed/host/Restart-Guest.ps1 -Execute
-CancelLogonPrompt` every time; it picks its quit task's run level from Outlook's own token. The
committed route landed on master meanwhile - `Register-InteractiveTask.ps1 -RunLevel Limited`, the
live tier's route (section 4 and section 8 item 22) - and it replaces that scratch helper: a
rebuild runs these steps through it.

| Step | What ran | Verdict | Index after | Checkpoint |
| --- | --- | --- | --- | --- |
| 1. First-run settings | `Set-OfficeFirstRunSuppressed.ps1 -Verify`, `-Execute`, `-Verify` | 10 OK and 3 FAIL - the same three classic-Outlook values as on the other guest, its `Options\General` key missing altogether - then 13 of 13 | no Outlook start; `INDEXED` at the baseline | `CP-11-FIRSTRUN-REPAIRED` |
| 2. Programmatic access (Q80) | `-SelfTest` 43/0, `-Execute`, Outlook started unelevated on the tier profile, `-Verify` from a Limited task | `NO-PROMPT`, both accounts' `SmtpAddress` in 1.5 s all told. **No control, and one would have proved nothing here**: Windows Security Center reported the antivirus up to date (`0x061100`) while Defender reported its signatures 372 days old - so the guard's trigger was absent (the script's banner) | `INDEXED`, 20,048 | `CP-12-PROGRAMMATIC-ACCESS` |
| 3. Mail sink | `Install-MailSink.ps1 -LogLevel debug -Execute`, graceful restart, `-Verify`; `New-TierProfile.ps1 -StoreSinkPassword -Execute`; Outlook started unelevated | `SINK-READY` twice, the sink up with the boot; a password stored on both accounts; no logon dialog; the sink logged `read USER tier` and `read USER identity`, each with `read PASS any-value` and a `STAT` | `INDEXED`, 20,048 | `CP-13-MAIL-SINK` |
| 4. Add-in | `Publish-AddInPayload.ps1` on the host from `d498004` (host unchanged), `Install-OutlookAIAddIn.ps1` `-SelfTest` 85/0, `-Verify`, `-Execute`, graceful restart, `-Execute` | `NOT-INSTALLED`, then `ADDIN-READY` twice: VSTO `v4R` absent, then 10.0.60917; tuning state 8.3 s and 3.6 s after the start; the trust entry kept the second time; the index exclusion state `UNCHANGED` by both runs. The installer's first-run Outlook is started over COM from the elevated task, so it is elevated - it did not disturb the index | `INDEXED`, 20,048 | `CP-14-ADDIN-READY` |
| 5. Signature | the server published from `5c62be5`'s McpServer tree; Outlook started unelevated; the two profile entries read; `Set-AccountSignature.ps1 -Account identity@vm.invalid -Execute` from a Limited task; the entries read again; the product's `list_signatures` asked separately | `New Signature` = `Identity` on `00000004` (clsid `{ED475411-...}`, `Email` `identity@vm.invalid`), nothing on `00000005` (the `identity.pst` data-file entry); `Identity.htm`, `.rtf`, `.txt` written; the separate read-back: account `identity@vm.invalid`, newMessage `Identity`, and `tier@vm.invalid` with none | `INDEXED`, 20,048 | - |
| 6. Suite | `Publish-LiveTierPayload.ps1 -Ref 5c62be5` (54 packages; the feed restores everything), the guest's old `src` and feed kept as `*.2026-09-17` and fresh ones expanded; `Install-DotnetSdk.ps1 -Execute` - the SDK present, the installer skipped; it writes the `NuGet.config` a fresh `src` lacks, without which `-Verify` stops at `SDK-ONLY` - then `-Verify` from a new session | `TEST-READY` both times: **3,041 tests discovered**, 17 run and passed, 35 s and 11 s; the `McpServerExePath` the guest's build bakes in names an exe that exists | `INDEXED`, 20,048 | `CP-15-SIGNATURE-SUITE-STAGED` |

**The interruption, and why step 5 ran twice.** On 2026-09-24 the first pass of step 5, with a
server from `d498004` that already wrote the account entry, also ran a scratch COM probe: an
unsaved MailItem in the identity store's Drafts with `SendUsingAccount` pinned, `GetInspector`,
`HTMLBody` read, `Close(olDiscard)`. It saw the signature inserted, and a census of every folder of
both stores before and after found nothing added. The session then stopped, and both guests were
saved to disk for three days. **That probe created an item from ad-hoc code, which mailbox-safety
rule 1 forbids on the guests as well**, so on 2026-09-27 the guest was restored to
`CP-14-ADDIN-READY` - discarding the probe and everything after it - and step 5 was redone creating
no item at all; `CP-15` descends from that pass. Whether Outlook inserts the signature into a new
mail is left to the live tier (`LiveDraftOptionsTests`). The resumed guest, before the restore, still
read `INDEXED`, with Outlook running from the probe's pass and its clock three days behind until
time sync caught it up within seconds; after the restore, `SINK-READY` and `INDEXED` both held with
nothing repaired.

**Also found:** `Install-MailSink.ps1 -Verify` on a guest resumed from saved state reported the sink
as started "-199,807 s after boot" - `LastBootUpTime` moves with the clock jump. Cosmetic; every
check passed.

### 4.2b The indexed guest rebuilt on the Q87 route - `OutlookAI-Indexed`, 2026-09-27

**Why this section exists.** The identity account of every checkpoint above, `CP-09-IDENTITY-ACCOUNT`
on, delivers into the hidden root of an `AddStoreEx` PST, and a minted store cannot be attached under
the same name where that one already is (section 2.8b). So the guest was rebuilt from
`CP-08B-RESTORED-BEFORE-IDENTITY` on the Q87 route and taken back through section 4.2's steps, from
master `c46074e`. Every Outlook start NOT elevated but one - the add-in installer's own first-run
Outlook in step 4.4, which it starts over COM from its `RunLevel Highest` task, as it did in section
4.2 - everything that attached to Outlook through `Register-InteractiveTask.ps1 -RunLevel Limited`,
every close `Testbed/host/Restart-Guest.ps1`. No population, no live tier. Raw logs:
`.work\g1-rebuild-q87\` in the main checkout.

| Step | What ran | Verdict | Checkpoint |
| --- | --- | --- | --- |
| Restore | `Restore-VMSnapshot CP-08B-RESTORED-BEFORE-IDENTITY`, master's guest scripts staged (every hash equal) | default `OutlookAI-Tier`, no identity account, no `ImportPRF` pending, `PreventIndexingOutlook` absent, no scope rule, 0 Outlook rows (`NOT-IN-SCOPE`); WSC `0x061100` | - |
| 1. Identity (Q87) | `-Phase Mint -Execute`; `OUTLOOK.EXE /PIM IdentityMint` started by a `-RunLevel Limited` job; CaptureMint; `Rename-OutlookStore.ps1`; graceful restart; `-Phase Import -Execute`; the tier profile started (it imported the account); the attach; **CaptureStore - blocked, see below**; restart; `Set-OutlookProgrammaticAccess.ps1 -Execute` (brought forward from step 4.2); start; CaptureStore; restart; Bind; `New-TierProfile.ps1 -StoreSinkPassword -Execute`; start; `-Phase Verify -TrySmtpAddress` | as section 4.1b, line for line: the minted store `Outlook Data File`, mask `0xFF`, Inbox designated and visible, 14 folders, 0 items; CaptureStore PASSED from the tier profile; Verify `delivers into 'Inbox' (visible=True, PST node id 0x8082)`, 2 accounts on 2 stores, both `SmtpAddress` reads, no logon dialog | `CP-09C-IDENTITY-REAL-INBOX` |
| 2. Indexed | `Set-OutlookIndexingDisabled.ps1 -Enable -Execute`; `Start-OutlookUnelevated.ps1 -Profile CorpusProfile` and `-Verify -SettleMinutes 1 -WaitMinutes 30 -MinimumOutlookRows 20000`; restart; the same on `OutlookAI-Tier`; restart | the scope was already IN - the step-1 Outlooks, NOT elevated, had added the rule themselves (`included=True reason=USER`, 32 rows); `-Enable` wrote policy 0 and re-asserted the rule; with the corpus profile open the Outlook rows reached 20,000 10.3 min in and 20,059 by 11.4 min, `INDEXED` at 12.5 min: **20,059 rows** - corpus 20,028, tier 16, identity 15 - unchanged by the tier profile's start after it | `CP-10C-INDEXED` |
| 3. Q92 evidence | the Q92 agent's read-only probe (`DIRECTORY='mapi16://{SID}/'`, `SCOPE` counts), and the store hash computed on the host from each store's `StoreID` | below | - |
| 4.1 First-run | `Set-OfficeFirstRunSuppressed.ps1` `-Verify`, `-Execute`, `-Verify` | 10 OK and the same 3 FAIL, then 13 of 13 | `CP-11C-FIRSTRUN-REPAIRED` |
| 4.2 Programmatic access | (`-Execute` in step 1) `-Verify` from a Limited job | `NO-PROMPT`, both `SmtpAddress` in 1.1 s | `CP-12C-PROGRAMMATIC-ACCESS` |
| 4.3 Mail sink | `Install-MailSink.ps1 -LogLevel debug -Execute`; restart; `-Verify`; `-StoreSinkPassword -Execute` (both `ours` already); the tier profile started | `SINK-READY` twice, the sink up 4 s after the boot; no logon dialog; `read USER tier` and `read USER identity`, each with `read PASS any-value` and a `STAT` | `CP-13C-MAIL-SINK` |
| 4.4 Add-in | built from `c46074e` (host unchanged); `-SelfTest` 85/0, `-Verify`, `-Execute`, restart, `-Execute` - from a `RunLevel Highest` task, as the VSTO runtime needs, so the installer's first-run Outlook is the one start here that is not unelevated | `NOT-INSTALLED`, then `ADDIN-READY` twice (tuning state 3.5 s after the start both times; trust entry kept the second time; the index exclusion state `UNCHANGED`); the installer's headless Outlook had exited by itself within 11 s and 20 s; `INDEXED`, 20,059, after it | `CP-14C-ADDIN-READY` |
| 4.5 Signature | the server published from `c46074e`; entries `00000004` and `00000005` read; `Set-AccountSignature.ps1 -Execute` from a Limited job; read again; `list_signatures` asked separately | `New Signature` = `Identity` on `00000004` (the POP3 account) and nothing on `00000005` (the minted file's entry, `Account Name` `identity@vm.invalid`); the three files written; the read-back `identity@vm.invalid` newMessage `Identity`. No item created | - |
| 4.6 Suite | `Publish-LiveTierPayload.ps1 -Ref c46074e`, old `src` and feed kept as `*.2026-09-17`, fresh ones expanded, `Install-DotnetSdk.ps1 -Execute` (writes `NuGet.config`), `-Verify` from a new session | `TEST-READY` twice: **3,105 tests discovered**, 17 run; `McpServerExePath` names an exe that exists | `CP-15C-SIGNATURE-SUITE-STAGED` |

`INDEXED` held at every check after step 2 - 20,059 rows, the catalog `IDLE`, nothing queued - with
Outlook closed and with it running NOT elevated on `OutlookAI-Tier`, and after the add-in
installer's first-run Outlook (started from its elevated task; that Outlook's own token was not
read).

**That one elevated start is gone from the procedure since 2026-10-03 (Q100, option 3).** `Install-OutlookAIAddIn.ps1` now runs as `-Phase Install` from the
elevated task, which never starts Outlook, and `-Phase FirstRun` from a `-RunLevel Limited` one,
which starts Outlook NOT elevated and reads that Outlook's token (section 2.3; `Testbed/README.md`
section 1, steps 5b and 7c). Step 4.4 above is the old single `-Execute`, and this guest still
carries what it installed - `-Verify` reads it as before, since it has no install record. The
two-phase form ran on `OutlookAI-Unindexed` the same day (section 2.3).

**The guard prompt, and why Q80 came first.** CaptureStore's first attempt, about two minutes after
the restart that closed the mint profile, raised the Object Model Guard prompt ("A program is trying
to access email address information stored in Outlook") and its COM read blocked behind it - the
phase has no deadline - until the job's own time limit ended the job 15 minutes later; the orphaned
prompt was then answered **Deny** through its own `WM_COMMAND` (README step 4d; Deny grants nothing).
Windows Security Center read `0x061100` - signatures up to date - both before and after, its
timestamp 16 s after that read began. So a guest without `Set-OutlookProgrammaticAccess.ps1` can
prompt at any moment, whatever one WSC reading says, and the route of section 2.8b needs the values
first. `OutlookAI-Unindexed` never met this: it had them from `CP-07`.

**The display names, stage by stage.** Over COM (`Store.DisplayName`, the root's name the same): after
the mint `Outlook Data File`; after the rename `identity@vm.invalid`; after the attach
`identity@vm.invalid`; at CaptureStore and Verify `identity@vm.invalid`. In the registry, each
profile's service section `PR_DISPLAY_NAME_W`: `IdentityMint` - `Outlook Data File` after the mint,
`identity@vm.invalid` after the rename; `OutlookAI-Tier` - `identity@vm.invalid` from the attach on.

**What the index says (Q92).** `DIRECTORY='mapi16://{SID}/'` lists three store roots in 2 ms:
`identity@vm.invalid($be889d8b)`, `Outlook Data File($23a27f0d)` (the corpus, another profile's store)
and `tier@vm.invalid($93f42b43)`. The identity store is filed under **its address and a NEW hash**,
`be889d8b` - section 8 item 24's rule exactly: the name is the store's own `PR_DISPLAY_NAME`, now the
address, and the hash follows the file's path, which moved from `identity.pst` (`b25ac20a`) to
`Outlook Data File - IdentityMint.pst`. The host reproduces all three hashes (`be889d8b`, `93f42b43`,
`23a27f0d`) - the identity store's from the `Store.StoreID` CaptureStore recorded, the other two
from their profile `PR_ENTRYID`s, which item 24 found equal to `Store.StoreID` for a PST. **No two stores share a name any more** - before the rebuild the
identity store and the corpus were both `Outlook Data File`. The mint profile mounts the same file, so
it adds no fourth root. The identity store's 15 rows are all folders; the product's discovery sample
(`TOP 2000 ... Kind='email'`) saw only the corpus, as section 8 item 24 found.

### 4.2c The populations built - `OutlookAI-Indexed`, 2026-10-03 (Q98 (f))

**Why this section exists.** The indexed guest's populations, the morning Q98 (f) was measured and
decided (section 3b): undated CONTACTS, on this guest only. From `CP-15C-SIGNATURE-SUITE-STAGED`, on
this guest only: the bystander, the three populations, the store names read off the tier profile, the
settings, the hub rebuild with its index wait, a checkpoint - and no live run, which another agent runs.
**Every Outlook start NOT elevated** and every step that attaches to Outlook in a `RunLevel Limited` job
(each printed `run level: Limited - this token is NOT elevated`), every close
`Testbed/host/Restart-Guest.ps1 -Execute`, every mailbox write through the corpus tool or
`Add-OutlookPstStore.ps1`. The tools were published from this work's branch (`52417d2`, the
contacts option); master had not got it yet. Raw logs: `.work\g1-cp16c\` in the main checkout.

| Step | What ran | Verdict |
| --- | --- | --- |
| Restage | `Publish-GuestPayload.ps1` at `52417d2` on the host, the tools expanded on the guest (the old ones kept as `tools.2b5e2c6`, the server left at `c46074e`'s), ten guest scripts copied | tools `99.99.99.0+6d01e7288f9d46bab8bebd956eac31c18dacfa90`; every script's hash the same on guest and host (`Reset-HubPopulation.ps1` `BFBE3B7B56FB43E5`, `52417d2`'s; the committed one differs from it in its banner comment alone, rewritten after the run) |
| Baseline | `Set-OutlookIndexingDisabled.ps1 -Verify -SettleMinutes 1 -MinimumOutlookRows 20000`, Outlook closed | `INDEXED`, 20,059 rows: Corpus A 20,028, tier 16, identity 15 |
| 1. The bystander | `Start-OutlookUnelevated.ps1 -Profile OutlookAI-Tier`; `Add-OutlookPstStore.ps1 -ProfileName OutlookAI-Tier -DisplayName bystander@vm.invalid -Path C:\OutlookAI-Tier\bystander.pst -Execute`, then `-ListOnly` | `before : Store.DisplayName='Outlook Data File'`, `after : Store.DisplayName='bystander@vm.invalid'`; the tier profile holds 3 stores - `tier@vm.invalid` (`Outlook.pst`), `identity@vm.invalid` (`Outlook Data File - IdentityMint.pst`), `bystander@vm.invalid` (`bystander.pst`) - and 2 accounts. **Not Corpus A**, which only the corpus profile mounts |
| 2. The corpus profile | `Restart-Guest.ps1`; `Set-DefaultOutlookProfile.ps1 -Name CorpusProfile -Execute`; `Start-OutlookUnelevated.ps1 -Profile CorpusProfile`; the three stores attached by path while empty; `corpus-folders` of all four | every name byte-identical; 4 stores, 0 accounts; hub every default folder, all `items=0`; the bystander `Deleted Items` only; the identity store all but Junk Email, all `items=0`; Corpus A `Inbox 10912`, `Sent Items 4964`, `Deleted Items 2473`, `Junk Email 1663`, `Drafts 0` - its Deleted Items twelve over its plan's 2,461, at `CP-15C` already |
| 3-5. Builds | `corpus-probe`, `corpus-build` dry, `--execute`: `hub-indexed` 8181 and `bystander-indexed` 8282 with `--undated-contacts`, `identity-indexed` 8383 without | below |
| 6. After | `corpus-folders` of all four | hub `Inbox 24` (`-Projects 6`, `-Notices 12`), `Sent Items 14`, `Contacts 12`; bystander `OutlookAI-Corpus-Folder-6 172` (`-Projects 40`, `-Suppliers 32`), `OutlookAI-Corpus-Folder-10 42 contacts`, `-5 56`, still no Inbox, Drafts or Junk Email; identity `Inbox 5`, `Sent Items 3`; Corpus A unchanged |
| 7. The index | `corpus-indexed` for each, `--wait-seconds 900`, Outlook still up NOT elevated; then `-Verify` | each complete at its first ask - below; `INDEXED`, 20,522 rows: bystander 374, tier 97, identity 23, Corpus A 20,028 |
| 8. Settings | `Restart-Guest.ps1`; `testbed.json`'s section filled from step 1's read; `New-LiveTestSettings.ps1 -VMName OutlookAI-Indexed`; `Copy-ToGuest.ps1` | rendered and admitted - Portable, hub `tier@vm.invalid`, 3 watched, indexed `tier@vm.invalid, bystander@vm.invalid`, bystander `bystander@vm.invalid`, throwaway `throwaway@vm.invalid`, probe term `invoice`, the SF-6 probe on the hub, **no corpus**, the sink on loopback; SHA-256 `BBC18D92A050847B53547A2989569B3EF980C8486DEEDFAA4D1B84034B2697AE` on host and guest |
| 9. Hub rebuild | `Reset-HubPopulation.ps1 -SelfTest` (Windows PowerShell 5.1), the dry run, then `-Execute` through `Register-InteractiveTask.ps1 -RunLevel Limited -TimeoutSeconds 3600` | `99 assertion(s), 0 failure(s)`; the dry run's `undated     the hub carries undated CONTACTS (Q98 (f)) - every verb gets --undated-contacts` and `run level   NOT elevated`; `-Execute` below |
| 10. State | `Restart-Guest.ps1`; the state read; `-Verify` | `outlook processes: 0`, `DefaultProfile: 'OutlookAI-Tier'`, `ImportPRF: ''`; `INDEXED`, 20,524 rows - the tier store's 99 two more than before, the folder rows of the two emptied subfolders the teardown moved into its Deleted Items (section 3b item 7) |

**What the builds printed** - the hub's whole run; the bystander and the identity store printed the same
lines but their own target folders and counts:

```
== undated probe ==
  undated in the INDEX, not the store (Q98 (f)): no delivery-time removal is attempted, and the store's date is reported, not judged - corpus-indexed checks the index
  contact      folder=True inFolder=True tag=True undated=False tableUndated=False class=True inTargetStore=True
Undated probe verified for contact: each lands in its own folder of the target store, keeps its tag and its class. ...
  undated items         : contact=12 - dated in the store, UNDATED in the index (Q98 (f)), for LiveOrderKeyCollationTests on the indexed guest
Build finished: created 68, already present 0, failed 0, 41,316 body bytes in 00:00:03 (19.4 items/s).
Census: 68 item(s) found for 68 planned; per folder found/planned: Sent Items=14/14, Inbox=24/24, Contacts=12/12, Inbox/OutlookAI-Corpus-Folder-Projects=6/6, Inbox/OutlookAI-Corpus-Folder-Notices=12/12. Every ordinal exists exactly once, in the folder the plan names.
Population read-back: 68 of 68 item(s) read; 4 of 4 conversation(s) grouped by the store under one id. ... 12 of them UNDATED IN THE INDEX - the right kind of item; the store gives 12 of them a delivery time Outlook will not remove, which the index does not use for this kind (Q98 (f)) - corpus-indexed checks the index.

bystander (anchor 2026-10-03T06:38:42Z):
Build finished: created 342, already present 0, failed 0, 263,818 body bytes in 00:00:14 (24.4 items/s).
Census: 342 item(s) found for 342 planned; per folder found/planned: Sent Items=56/56, Inbox=172/172, Contacts=42/42, Inbox/OutlookAI-Corpus-Folder-Projects=40/40, Inbox/OutlookAI-Corpus-Folder-Suppliers=32/32. ...
Population read-back: 342 of 342 item(s) read; 6 of 6 conversation(s) grouped by the store under one id. ... 42 of them UNDATED IN THE INDEX ...

identity (anchor 2026-10-03T06:39:44Z):
Undated probe: this population carries no undated item; nothing to probe.
Build finished: created 8, already present 0, failed 0, 5,501 body bytes in 00:00:00 (22.3 items/s).
Census: 8 item(s) found for 8 planned; per folder found/planned: Sent Items=3/3, Inbox=5/5. ...

corpus-indexed:
[    1 s] Index coverage: 68 of 68 population item(s) indexed (12 of them undated; 12 of those in the index, 12 with no received date); newest planned 2026-10-03T06:36:52Z, newest indexed 2026-10-03T06:36:52Z.
[    0 s] Index coverage: 342 of 342 population item(s) indexed (42 of them undated; 42 of those in the index, 42 with no received date); newest planned 2026-10-02T06:38:42Z, newest indexed 2026-10-02T06:38:42Z.
[    0 s] Index coverage: 8 of 8 population item(s) indexed (0 of them undated); newest planned 2026-09-27T23:13:42Z, newest indexed 2026-09-27T23:13:42Z.
```

No sweep found a probe item in any other store, before the probes, after them or after the teardown. The
bystander's contacts went into a typed stand-in, `OutlookAI-Corpus-Folder-10`, recorded in its manifest
(348 lines: the header, 342 items, 5 folders); the hub's into its own Contacts folder.

**The hub rebuild** (`Reset-HubPopulation.ps1 -Execute`, NOT elevated):

```
  undated     the hub carries undated CONTACTS (Q98 (f)) - every verb gets --undated-contacts
  run level   NOT elevated - the rebuild's Outlook starts at this level
=== corpus-teardown ... --anchor 2026-10-03T06:37:52Z --undated-contacts --manifest C:\OutlookAI-Q5\corpus-hub-indexed.jsonl --execute
Manifest records 68 item(s) and 2 created folder(s).
Teardown: considered 136, deleted 136, refused by rule 0, already gone 0, failed 0, folders removed 2.
Post-teardown scan finds 0 corpus item(s) remaining (expected 0).
=== corpus-build ... --anchor 2026-10-03T06:48:34Z --undated-contacts ... --execute
Build finished: created 68, already present 0, failed 0, 41,316 body bytes in 00:00:03 (22.6 items/s).
  OUTLOOK.EXE left 2s after the Quit.
=== starting Outlook for the live run, on 'OutlookAI-Tier', NOT elevated - this script runs NOT elevated, so directly: ...OUTLOOK.EXE /profile OutlookAI-Tier
[    0 s] Index coverage: 68 of 68 population item(s) indexed (12 of them undated; 12 of those in the index, 12 with no received date); newest planned 2026-10-03T06:47:34Z, newest indexed 2026-10-03T06:47:34Z.
The frontier test can catch a local-time misreading until 2026-10-03T08:42:34Z - 110 min from now (115 min on this guest's UTC offset of 02:00:00). START THE RUN NOW, by Testbed/README.md section 4c, with:
  the opt-in   $env:OUTLOOKAI_LIVE_OPT_IN = 'OAI-INDEXED'
  the filter   --filter "Category=Live&Requires!=DelegateStore&Requires!=CachedExchange"
```

| Checkpoint | State |
| --- | --- |
| `CP-16C-POPULATIONS-V2` (parent `CP-15C-SIGNATURE-SUITE-STAGED`; taken with the guest running, 2026-10-03 08:55 local) | Outlook not running; default profile `OutlookAI-Tier`; no `ImportPRF`; `INDEXED`, 20,524 rows; the hub at anchor `2026-10-03T06:48:34Z` with its twelve contacts (manifest SHA-256 `7A999122...`, its predecessor in `hub-history\`), the bystander at `06:38:42Z` with its forty-two (`E0D55AFB...`), the identity store at `06:39:44Z` (`EB2F0B06...`); Corpus A untouched (`0BCFA3DA...`, 20,001 lines); the live-test settings staged; the tools from `52417d2`, the server and the suite still `c46074e`'s |

**For the run, which is not part of this:** the suite on the guest is `c46074e`'s; re-stage it from
master first (`Testbed/README.md` step 8b). The run starts with step 9a at `-RunLevel Limited`. With
no corpus declared, the corpus tests print that they
have none, and the index tests measure the hub and the bystander - where `LiveOrderKeyCollationTests`
should now find the 12 and 42 undated rows `corpus-indexed` counted; that run is what shows they do.

**Next, planned here and NOT started: Corpus A at 160,000 items** (the decision of 2026-09-24, question E).
Estimated from tonight's rates: **about 2.5 to 3.5 hours in all**, within the 6-hour bar. The route the
rules leave (section 2.9): a NEW store, `Corpus A`, created empty in the corpus profile and attached to
the tier profile by path while still empty, then `corpus-build --count 160000` into it with a fresh
anchor - not an extension of the 20,000 in `Outlook Data File`, which no script may attach to the tier
profile now that it holds items, and whose 2026-09-15 anchor has left its 7-day window empty anyway.
A store that is not the profile's default builds through `PostAsNote` alone: 19-24 items/s tonight on
the populations' small items (the 2026-09-15 default-store build ran about 36 items/s through
Drafts-then-Move), so **about 1.8 to 2.2 hours of build**. The index keeps up with an unelevated
Outlook as it goes (tonight: every population complete at the first ask; the earlier crawl rate about
2,000 rows a minute, 80 minutes for 160,000 should it lag). The PST grows to about 8.6 GB (Corpus A is
1.07 GB for 20,000); the guest has 96 GB free, the host 284 GB. Then the settings gain the corpus block
and the indexed list its third entry, `corpusIdConvention` records the new seed, anchor and 160,000,
and a checkpoint follows. **BUILT the same morning by exactly that route - section 4.2d, checkpoint
`CP-17C-CORPUS-160K`.** The estimate held: 1 h 21 min of build at 33.0 items/s, and 2 h 32 min from
the first step to the checkpoint; the PST came to 8.5 GB. The settings, the hub rebuild and the
"For the run" note above are superseded there.

### 4.2d Corpus A at 160,000 items - `OutlookAI-Indexed`, 2026-10-03 (question E)

**Why this section exists.** The production-scale corpus decided on 2026-09-24 (question E, option (a);
section 2.9), built the same morning as section 4.2c - decided on the maintainer's behalf (D80 of
`Docs/overnight-review-2026-10-03.md`): guest one would otherwise sit idle while guest two's live run
finds the fixes both guests need. From `CP-16C-POPULATIONS-V2`, on this guest only, by the route
section 4.2c planned: a NEW store, `Corpus A`, created empty in the corpus profile and attached by path
to the tier profile while still empty, then built with a fresh anchor. **Every Outlook start NOT
elevated**, every step that attaches to Outlook in a `RunLevel Limited` job, every close
`Testbed/host/Restart-Guest.ps1 -Execute`, every mailbox write through the corpus tool or
`Add-OutlookPstStore.ps1`. The tools were section 4.2c's (`52417d2`, the corpus code master has);
`Build-Corpus.ps1` and `Reset-HubPopulation.ps1` were restaged from master (`76cdf31`) - the guest's
`Build-Corpus.ps1` was still the 2026-09-15 one - and `Set-OutlookIndexingDisabled.ps1` with the fix
below. Raw logs, both manifests and the build's whole output: `.work\g1-cp17c\` in the main checkout.

| Step | What ran | Verdict |
| --- | --- | --- |
| 0. The old manifest aside | Session 0, Outlook and the corpus tool not running: `corpus-vm-indexed.jsonl` moved to `C:\OutlookAI-Q5\corpus-history\vm-indexed.20260915T000000Z.jsonl`, its build log and the 2026-09-15 `Build-Corpus.ps1` beside it; the manifest copied off the guest | SHA-256 `0BCFA3DA...` before and after, on guest and host; nothing named `corpus-vm-indexed.jsonl` left - the id is the new corpus's now, and a manifest is named after its id |
| 1. Create it | `Set-DefaultOutlookProfile.ps1 -Name CorpusProfile -Execute`; `Start-OutlookUnelevated.ps1 -Profile CorpusProfile`; `Add-OutlookPstStore.ps1 -ProfileName CorpusProfile -DisplayName 'Corpus A' -Path C:\OutlookAI-Tier\corpus-a.pst -Execute`, then `-ListOnly`; `corpus-folders` | `decision : AddThenRename`, `after : Store.DisplayName='Corpus A'`; 5 stores, `Accounts.Count : 0`; a 271,360-byte PST holding `Deleted Items items=0` and no other default folder |
| 2. Attach it to the tier profile, empty | `Restart-Guest.ps1`; default `OutlookAI-Tier`; `Start-OutlookUnelevated.ps1 -Profile OutlookAI-Tier`; `Add-OutlookPstStore.ps1 -ProfileName OutlookAI-Tier -DisplayName 'Corpus A' -Path C:\OutlookAI-Tier\corpus-a.pst -Execute`, then `-ListOnly` | `before : Store.DisplayName='Corpus A'` - the name is the file's own (its root folder's), so the second profile needed no rename; the tier profile reads 4 stores - `tier@vm.invalid`, `identity@vm.invalid`, `bystander@vm.invalid`, `Corpus A` - and 2 accounts |
| 3. Dry run | `Restart-Guest.ps1`; default `CorpusProfile`; Outlook NOT elevated, 200 s; `corpus-folders` of all five stores; `Build-Corpus.ps1 -Store 'Corpus A' -CorpusId vm-indexed -Seed 7777 -Anchor 2026-10-03 -Count 160000 -Manifest C:\OutlookAI-Q5\corpus-vm-indexed.jsonl` | the plan below; the preflight `OK - the default profile has no accounts, Outlook is up and warm, and ImportPRF is not set`; `Dry-run complete; 160,000 item(s) would be created` |
| 4. Build | The same with `-Execute`, through `Register-InteractiveTask.ps1 -RunLevel Limited -TimeoutSeconds 28800 -TaskName OutlookAI-Corpus160k` - a task name of its own, because every job unregisters the shared one; watched from session 0 by the manifest's line count, the lease renewed as it went | 09:38 to 11:12 local: both probes verified, `created 160,000 ... failed 0` in 01:20:53, two censuses clean - below |
| 5. After | `corpus-folders` of all five stores | Corpus A `Deleted Items 19292`, `OutlookAI-Corpus-Folder-6 88037`, `-5 39709`, `OutlookAI-Corpus-Folder-Junk 12962`; the old corpus's `Deleted Items 2461` - twelve fewer, below - and its other folders as before; the hub, the bystander and the identity store unchanged |
| 6. The index | `Set-OutlookIndexingDisabled.ps1 -Verify -SettleMinutes 2 -WaitMinutes 90 -MinimumOutlookRows 180000`, Outlook still up on the corpus profile; again after the fix below; then a read-only census of Corpus A's index scope | first `NO-INDEXER`, wrongly - below; with the fix `INDEXED`, 180,518 rows on both readings, `store Corpus A($996dc7a9): 160006 row(s)`, the catalog `IDLE` with nothing queued; the census: 160,000 corpus rows, ordinals 1-160,000 each exactly once, every one with a received date, and 5 folder rows |
| 7. Settings | `testbed.json` (below); `New-LiveTestSettings.ps1 -VMName OutlookAI-Indexed`; `Copy-ToGuest.ps1`; `corpus-verify ... --window 7 --window 30 --window 60` | rendered and admitted - watched 4, indexed `tier@vm.invalid, bystander@vm.invalid, Corpus A`, bystanders `bystander@vm.invalid, Corpus A`, `corpus vm-indexed in 'Corpus A' ... windows 7/30/60 day(s)`; SHA-256 `9674ED3E7343D23856E7DBEC59F910F53482798F1FC3A45FEB1CFD63DF2E67DA` on host and guest; `Freshness: OK - anchor 2026-10-03T00:00:00Z (never re-anchored) ... Windows now/at-anchor: 7d=12,191/12,849, 30d=24,396/24,596, 60d=39,707/39,903`. Restaged the same day with the windows 30 and 60 only (`688FDB99...`, "How long it stays usable", below) |
| 8. Hub rebuild | `Restart-Guest.ps1`; `Reset-HubPopulation.ps1 -SelfTest`, the dry run, then `-Execute` at `-RunLevel Limited` | `99 assertion(s), 0 failure(s)`; teardown `considered 136, deleted 136 ... folders removed 2`, `0 corpus item(s) remaining`; `created 68`, census 68/68, read-back 68 of 68; `OUTLOOK.EXE left 2s after the Quit`; the index wait `[1 s] 0 of 68`, then `[16 s] 68 of 68 ... 12 with no received date`; anchored `2026-10-03T09:32:50Z`, 109 minutes of margin; exit 0 in 532 s |
| 9. Two profiles, one scope | The tier profile's Outlook, started by step 8, left running; `-Verify` at about 10 and 14 minutes | `INDEXED`, 180,520 rows, still exactly one `Corpus A($996dc7a9)` at 160,006 and one scope for every other store, nothing queued - item 5 of section 3b's "What only a guest can answer", answered |
| 10. State | `Restart-Guest.ps1`; the state; `-Verify` | `outlook processes: 0`, `DefaultProfile: 'OutlookAI-Tier'`, `ImportPRF: ''`, guest C: 85.7 GB free; `INDEXED`, 180,520 rows on both readings |

**What the build printed** (Build-Corpus's own log and the job's output, both in `.work\g1-cp17c\manifests\`):

```
  items                 : 160,000
  body bytes (total)    : 1,766,578,340  (mean 11,041)
  received range        : 2022-10-04T00:00:36Z .. 2026-10-02T23:59:16Z
  per folder            : Deleted Items=19,292, Sent Items=39,709, Inbox=88,037, Junk Email=12,962
  selected by window    : 1d=3,311, 7d=12,849, 30d=24,596, 60d=39,903, 90d=44,713, 365d=88,075
Cross-store residue sweep (before the probes): 12 probe item(s) of 'vm-indexed' found in 'Outlook Data File', which is NOT the target; 12 deleted by the two-key rule.
  target store: NOT the profile's default store - only the rungs whose item is never unsent (PostAsNote) are probed; every other rung files its item in the default store's Drafts first
  target folder: 'OutlookAI-Corpus-Folder-6' - a STAND-IN: the store has no visible Inbox of its own, and keeps none
  PostAsNote                   target=OutlookAI-Corpus-Folder-6 visible=True store=target landedIn=OutlookAI-Corpus-Folder-6 parentMatches=True inFolderTable=True sentFlag=True usable=True
Placement: VERIFIED via PostAsNote. Items will live in the folders the plan names.
  PropertyAccessorDates        requested 2026-09-03T00:00:00Z wrote 2026-09-03T00:00:00Z readBack 2026-09-03T00:00:00Z daslIn=True daslOut=True usable=True
Date fidelity: VERIFIED via PropertyAccessorDates. Received dates drive DASL selection.
Cross-store residue sweep (after the probes): no probe item of 'vm-indexed' in any other store.
  progress: created 50,000, skipped 0, failed 0, remaining 110,000, 549,758,351 body bytes, 00:24:17 elapsed
  progress: created 100,000, skipped 0, failed 0, remaining 60,000, 1,110,739,011 body bytes, 00:50:00 elapsed
Build finished: created 160,000, already present 0, failed 0, 1,766,578,340 body bytes in 01:20:53 (33.0 items/s).
Census: 160,000 item(s) found for 160,000 planned; per folder found/planned: Deleted Items=19,292/19,292, Sent Items=39,709/39,709, Inbox=88,037/88,037, Junk Email=12,962/12,962. Every ordinal exists exactly once, in the folder the plan names.
manifest: 23557073 bytes, 160004 line(s), sha256 AB395B8157AACD0401518CFCFE32DD06C5534EF178B1BA0C090B790C3D944D42
pst: 8479220736 bytes
```

The rate held between 27 and 36 items/s for the whole build, the corpus tool's working set growing
from 53 to 194 MB and Outlook's staying under 90 MB; the guest's C: went from 96.0 to 86.5 GB free and
the host's E: from 136.1 to 125.9 GB. The index kept up behind it: at 10:10, with about 65,000 items
built, it held 53,932 of them and had 10,528 notifications queued, and by 11:15 - fifteen minutes after
the last item - the catalog was `IDLE` with nothing queued. The manifest has 160,000 item lines and three
folder lines: the stand-ins for the plan's Inbox (`OutlookAI-Corpus-Folder-6`), Sent Items (`-5`) and
Junk Email (`OutlookAI-Corpus-Folder-Junk`); a store attached with `AddStoreEx` has only Deleted Items of
its own (section 2.6), and the plan's Deleted Items went there.

**The index check that said NO-INDEXER, and its fix.** `Set-OutlookIndexingDisabled.ps1 -Verify` counts
every Outlook row in the catalog, per store, on each of its two readings. It did that through ADO with the
default command timeout, 30 s, and at 180,989 catalog items both readings failed at exactly 30 s with
`QUERY_E_TIMEDOUT` (`0x80041607`) - and a probe that fails is `NO-INDEXER`, so the script called a
complete, idle index absent. The same had happened once, mid-build, at 10:09 (74,444 rows on the next
reading, in 26 s). The count now runs under its own timeout, `$CountCommandTimeoutSeconds` = 900; with it
each reading took about 70 s and the verdict was `INDEXED`. The TOP 1 probes keep the default.

**The twelve items over plan in the old corpus.** `CP-16C` recorded that the 20,000-item corpus's Deleted
Items held 2,473 against a plan of 2,461 (section 4.2c). The build's cross-store residue sweep found what
they were: probe items of corpus `vm-indexed` - by every sign the 2026-09-15 build's own, whose probes ran
twice against that store (`Build-Corpus.ps1`'s probe and the build's), six rungs each, and whose deletes
left them in its Deleted Items, where nothing swept - and it deleted them by the two-key rule (each one's
subject parses as the corpus's reserved probe ordinal, and its EntryID came from that very scan). That store now holds its plan
exactly - Inbox 10,912, Sent Items 4,964, Deleted Items 2,461, Junk Email 1,663 - and its index scope
20,016 rows, twelve fewer. Nothing else in it changed.

**The old corpus stays where it is, inert** - decided on the maintainer's behalf. It is the corpus
profile's default store, so it cannot be detached, and nothing reads it: the tier profile does not mount
it, and its rows sit under their own scope, `Outlook Data File($23a27f0d)`. Its manifest is in
`corpus-history\` (and off the guest), so `corpus-teardown` can still empty it.

**How long it stays usable.** The tier refuses to start once a window the settings declare selects
nothing (`T2/LiveCorpusFreshness`). As built, this guest declared 7, 30 and 60 days - the example's
windows - and the 7-day window, which held 12,191 that day, would have emptied when the newest item,
`2026-10-02T23:59:16Z`, was a week old: from 2026-10-09 23:59:16 UTC the tier would have refused here
until the corpus was rebuilt, every week. A rebuild is the teardown of 160,000 items (or a new store)
and about 1 h 35 min of `Build-Corpus.ps1`.

**Decided the same day, on the maintainer's behalf: this guest declares the 30- and 60-day windows
only** (D103 of `Docs/overnight-review-2026-10-03.md`, the option recommended above). No live test asks
this corpus a question by window - it is the largest indexed store the latency bounds are timed
against, and a bystander the count tripwire censuses; `Settings.Corpus` is read only by the freshness
check - and the step-10 measurement scripts take their own window per run, so their 7-day default does
not bind the tier. (It does bind them: `Testbed/guest/Measure-SweepCost.ps1` measures the last 7 days
unless told otherwise, and after 2026-10-09 that window of this corpus is empty - on this guest, pass
`-WindowDays` explicitly.) **The corpus is now fresh until 2026-11-01 23:59:16 UTC**, when its newest item leaves
the 30-day window; after that the tier refuses on this guest until it is rebuilt. `Testbed/testbed.json`
records the windows and the date in the guest's corpus block, and `T1/LiveTestSettingsTemplateTests`
pins both: the windows `[30, 60]`, and the freshness check's own verdict on the committed seed, anchor
and count - fresh at 2026-11-01 23:59, the 30-day window empty from 2026-11-02 (and the example's
windows refusing from 2026-10-10). Rendered from `f5ab137` and staged, read back on the guest, and
checked there against the manifest with the same windows:

```
after: 1902 bytes, sha256 688FDB9944C081D1D4F6C1F1F89D52BF3E66A779E12DCDE10F1B52628E300226
host file: 1902 bytes, sha256 688FDB9944C081D1D4F6C1F1F89D52BF3E66A779E12DCDE10F1B52628E300226
corpus-verify --corpus-id vm-indexed --seed 7777 --anchor 2026-10-03T00:00:00Z --count 160000 --manifest C:\OutlookAI-Q5\corpus-vm-indexed.jsonl --window 30 --window 60
Manifest records 160,000 item(s), 160,000 of them dated; 159,988 agree on the shift now applied.
Freshness: OK - anchor 2026-10-03T00:00:00Z (never re-anchored), 10h 12m behind the clock. Windows now/at-anchor: 30d=24,374/24,596, 60d=39,695/39,903.
```

**That staged file is the guest's only change since the checkpoint**, so the checkpoint was not
retaken: `CP-17C-CORPUS-160K` holds the settings declaring 7, 30 and 60 (`9674ED3E...`), and the running
guest holds the 30-and-60 file (`688FDB99...`). Revert to the checkpoint, and that file must be staged
again - `New-LiveTestSettings.ps1 -VMName OutlookAI-Indexed`, then the `Copy-ToGuest.ps1` line it prints.

| Checkpoint | State |
| --- | --- |
| `CP-17C-CORPUS-160K` (parent `CP-16C-POPULATIONS-V2`; taken with the guest running, 2026-10-03 11:56 local) | Outlook not running; default profile `OutlookAI-Tier`; no `ImportPRF`; `INDEXED`, 180,520 rows - `Corpus A($996dc7a9)` 160,006; Corpus A at `C:\OutlookAI-Tier\corpus-a.pst` (8,520,360,960 bytes), mounted in both profiles, its manifest `AB395B81...` (160,004 lines); the old corpus inert, its manifest in `corpus-history\`; the hub at anchor `2026-10-03T09:32:50Z` with its twelve contacts (`8A1257E9...`), the bystander and the identity store as at `CP-16C`; the live-test settings with the corpus staged (`9674ED3E...`, windows 7, 30 and 60 - since replaced on the running guest by `688FDB99...`, windows 30 and 60, above); `Set-OutlookIndexingDisabled.ps1` with the count fix, `Build-Corpus.ps1` and `Reset-HubPopulation.ps1` from master; the tools `52417d2`'s, the server and the suite still `c46074e`'s |

**For the run, which is not part of this:** as section 4.2c says - re-stage the suite from master first
(its hub-freshness check must know the `|u:contacts` marker), then step 9a at `-RunLevel Limited`.
The suite then finds Corpus A in the settings: the freshness check runs at start, the corpus is
the largest indexed store the latency bounds are timed against, and the count tripwire censuses it as a
bystander. **Before 2026-11-01 23:59 UTC**, or after a rebuild.

### 4.2e All three kinds, the sized contest and Corpus A's stand-ins - `OutlookAI-Indexed`, 2026-10-03 (D62 (b), D74, D101)

**Why this section exists.** The maintainer's answers of 2026-10-03 to D62 (all three kinds), D74 ("no
luck") and D101 ("measure if relevant"), on guest one; decisions D126-D133 of
`Docs/overnight-review-2026-10-03.md`. Two phases, each from `CP-17C-CORPUS-160K` and back to it with the
resting 30/60 settings staged, the guest saved and the lease released: **P1** (the premise, before anything
was built) with this branch's tools at `50221b3`, and **P2** (the builds, the D101 measurements, a live run
and a checkpoint) with its server, tools and suite at `086a787`. Every Outlook start NOT elevated, every step
that attaches to Outlook in a `RunLevel Limited` job, every close `Testbed/host/Restart-Guest.ps1`, every
mailbox write through the corpus tool or the hub rebuild. Raw logs: `.work\g1-d62\` of the agent worktree
`a24876cb`.

| Step | What ran | Verdict |
| --- | --- | --- |
| P1 premise | `corpus-probe --population hub --store tier@vm.invalid --all-kinds --undated-index-wait 180` (throwaway items, deleted by the two-key rule) | the appointment and the task took `2026-08-03T09:32:50Z` and read it back; the index dated both **at that instant, 9 s after their save** (`DATED AS WRITTEN`) while their `System.Message.DateSent` and `System.DateModified` stayed at the save itself; the contact `<null>`; exit 0 |
| P1 folders | `corpus-folders` of Corpus A, read-only | defaults: Deleted Items only (Inbox, Sent Items, Outbox, Drafts, Junk Email, Calendar, Contacts, Tasks ABSENT); tree: Deleted Items 19,292, `OutlookAI-Corpus-Folder-6` 88,037, `-5` 39,709, `-Junk` 12,962 - the 160,000 |
| P1 sweep cost | `Measure-SweepCost.ps1 -Store 'Corpus A' -WindowDays 30` as it stood | the new resolver right (`PR_VALID_FOLDER_MASK 0xC9`: Inbox and Sent Items ABSENT, Junk Email ABSENT through the absent Inbox, Deleted Items its own); then `Method 'System.Object[].Count' not found` - the unroll, fixed in `787c734` |
| P2 bystander | the contacts population torn down by its own manifest (`--undated-contacts`), that manifest kept as `bystander-history\bystander-indexed.20261003T063842Z.contacts.jsonl`, the all-kinds one built at the SAME anchor, `2026-10-03T06:38:42Z` | teardown 684 deleted, 5 folders removed, 0 left; probe: both planned `2024-10-02T06:38:42Z` and read back; 342 built in 11 s; census 342 of 342 (Calendar 14, Contacts 14, Tasks 14); read-back 28 appointments and tasks at their planned instant, the 14 contacts store-dated; **index 342 of 342 at its first ask - 14 with no received date, 28 at their planned instant**, newest `2026-10-02T06:38:42Z` as before; manifest `259A0F27...` (350 lines) |
| P2 D101 | on the same Outlook: `corpus-folders`, `Measure-SweepCost.ps1` (30 days, 2 passes, without and with `-OpenItems`), the product's sweep of Corpus A through the shipped server (read-only tools, a scratch stdio driver), `Invoke-GuestMeasure.ps1 -Store 'Corpus A' -ScanFolder OutlookAI-Corpus-Folder-6` | below |
| P2 hub | `Reset-HubPopulation.ps1 -Execute` (this branch's), `RunLevel Limited` | "torn down as undated contacts only (--undated-contacts); built with appointments, contacts and tasks (--all-kinds)", the move noted; teardown 136 deleted, 2 folders; probe planned `2026-08-03T17:26:22Z`, read back; 68 built; **index 68 of 68 after 16 s: 4 with no received date, 8 at their planned instant; newest planned = newest indexed = `2026-10-03T17:25:22Z`** - the frontier untouched; 109 min of margin |
| P2 live | the guest's filter, `OAI-INDEXED` opt-in, `RunLevel Limited`, 626 s | 123 tests: 107 passed, 16 failed - **every one of the 16 also failed in another agent's run of master's suite on the contacts populations the same afternoon**, with the same message (12 x `Store 'Corpus A' not found among 3 discovered index scopes` and one `store scope not discoverable in the index` - store discovery, being fixed elsewhere; the hub's top-100 search at exactly 100, as with the twelve contacts; the apostrophe-in-a-folder-name search; the Outlook-exit COM case); that run's 17th, a timing race, passed here; 0 Outlook crashes |
| P2 checkpoint | `Restart-Guest.ps1`, then `CP-18C-ALL-KINDS` | below |

**The sized contest and the collation, from that live run** - the order-key tests measure the hub and the
bystander before they reach Corpus A, where store discovery stops them:

```
NullCollation  store=tier@vm.invalid rows=103 undated=28 firstUndated=75 lastDated=74 verdict=NULLS LAST (guard rarely fires)
               store=bystander@vm.invalid rows=380 undated=28 firstUndated=352 lastDated=351 verdict=NULLS LAST (guard rarely fires)
Floor          store=tier@vm.invalid rows=75 undated=0 undatedWithoutTheFloor=28
               store=bystander@vm.invalid rows=352 undated=0 undatedWithoutTheFloor=28
WidenedSearch  store=tier@vm.invalid contest: 28 undated row(s) against Top 17, fetched as TOP 44 (27 row(s) of over-fetch room) - if the undated rows sort ahead, the statement can hold at most 16 dated row(s), fewer than 17
               store=tier@vm.invalid top=17 sqlTop=44 statementRows=44 statementDated=39 predictedDated=39 widened=17 (dated 17) mailKindOnly=17 (dated 17) ... guard=not needed (...)
               store=bystander@vm.invalid contest: 28 undated row(s) against Top 17, fetched as TOP 44 ...
               store=bystander@vm.invalid top=17 sqlTop=44 statementRows=44 statementDated=44 predictedDated=44 widened=17 (dated 17) mailKindOnly=17 (dated 17) ... guard=not needed (...)
```

So the provider sorts a row with no `System.Message.DateReceived` LAST under `DESC` inside a mapi `SCOPE`,
and accepts the `1601` floor literal, which excludes exactly those rows - the two facts the order-key guard
was written not to need (`Docs/magic-numbers.md`). The undated rows are more than the contacts: 28 in each
store, the rest folder rows, which carry no received date either; the contest counts whatever the index
leaves undated. Both stores are contested (twelve rows or more), the unguarded statement held exactly what
the wider sample predicted, and the guard was not load-bearing - on this provider it never is, and the test
now says so every run. The frontier test and the completeness oracle passed on the all-kinds hub (the oracle
56 of 56 for each of three terms).

**D101, measured on Corpus A** (Outlook on the account-less profile, which mounts it):

* **The product's sweep is right about it.** A search scoped to Corpus A sweeps
  `"folders":["Corpus A/Deleted Items"]`, `foldersSwept 1`, `foldersAbsent 3`, `foldersSkipped 0`, from the
  store's frontier `2026-10-02T23:59:16Z` less its 10-minute margin; the index tier returns hits from all four
  folders, stand-ins included, and a search scoped to the stand-in `OutlookAI-Corpus-Folder-6` sweeps that
  folder. No default folder is created, none is mistaken for another, and the absent three are not reported as
  gaps - a data file with no Inbox has nothing arriving in one.
* **`Measure-SweepCost.ps1`, first run** (fixed): every folder sorted; 28.5-35.9 ms a row walking the table,
  34.9-43.3 ms with `-OpenItems` - PowerShell's late-binding cost more than Outlook's, so only the difference,
  about +7 ms a row, speaks for opening an item; the stand-ins cost what Deleted Items costs.
* **`Invoke-GuestMeasure.ps1`**: its unscoped sweeps read 12 items across the five stores (every store here is
  indexed, so each is swept from its frontier) - they measure an unindexed corpus only, which its header now
  says; its scan of the stand-in took 372 ms and the whole-store 365-day scan 461 ms, neither timed out.

| Checkpoint | State |
| --- | --- |
| `CP-18C-ALL-KINDS` (parent `CP-17C-CORPUS-160K`; taken with the guest running, 2026-10-03 19:42 local) | Outlook not running (the restart closed it); default profile `OutlookAI-Tier`; the hub all-kinds at anchor `2026-10-03T17:26:22Z` (`D08B4C19...`), the bystander all-kinds at `06:38:42Z` (`259A0F27...`, its contacts manifest in `bystander-history\`), the identity store as at `CP-16C` (`EB2F0B06...`), Corpus A as at `CP-17C` (`AB395B81...`); the server, tools and suite at `086a787`; the live-test settings rendered from this branch, windows 30 and 60 (`4702979C...`); E: 227.7 GB free |

**Guest one RESTS on `CP-17C-CORPUS-160K`** with the 30/60 settings (`FDDA110B...`), as before: the contacts
populations stay its resting state until this branch is merged. **After the merge**, restore
`CP-18C-ALL-KINDS` instead - its hub is rebuilt by every run anyway (the rebuild keeps all three kinds from
then on), and its bystander is the one that needs the all-kinds build. The same date applies: **before
2026-11-01 23:59 UTC** for Corpus A's 30-day window (Q108). *Once Q130 (a) is merged, runs restore
`CP-20C-FROZEN-CLOCK` instead (section 4.5): CP-18C-ALL-KINDS frozen at its own instant, whose clock never
reaches that date.*

### 4.2f The live tier's first runs - `OutlookAI-Indexed`, 2026-10-03

**Why this section exists.** The indexed guest's first full live runs: the index tier
(`Requires=SearchIndex`) on a guest for the first time, with the 160,000-item Corpus A mounted, and the
first runs through `Testbed/host/Invoke-LiveTierOnGuest.ps1` (`Testbed/README.md` section 4c), written
after run 1 had been driven by hand. Every run: the start checkpoint restored, the commit's payloads,
settings (30/60) and guest scripts staged, TEST-READY, `Restart-Guest.ps1 -Execute`, step 9a at
`-RunLevel Limited` (and 9a-ii while it existed), the suite at `-RunLevel Limited` with
`OUTLOOKAI_LIVE_OPT_IN = 'OAI-INDEXED'` and
`--filter "Category=Live&Requires!=DelegateStore&Requires!=CachedExchange"`, then the resting
checkpoint restored, the settings staged on it, the guest saved, the lease released. Every fix went
in on the host first with T1 tests and was proven on the build VM (`Invoke-TestsOnBuildVm.ps1`: 3,613
of 3,613 at `6143b4b`, 3,619 at `e88f5de`, 3,558 at the merge `6837d32`, every self-test each time).
Results: `.work\g1-live-green\` (run 1) and `.work\guest-live-runs\<run>\` (the rest) in worktree
`agent-a634a99d582147265`.

| Run | Revision | From | Total | Passed | Failed | Suite | Outlook |
| --- | --- | --- | --- | --- | --- | --- | --- |
| 1 | `e0802ca` (master), by hand | `CP-17C` | 123 | 106 | 17 | 10.9 min | no crash |
| 2 | `5e233d1` (fixes 1-4 below) | `CP-17C` | 123 | 122 | 1 | 11.5 min | no crash |
| diag | `1b15834`, `-FilterSuffix` two tests, `-SkipHubReset` | `CP-17C` | 2 | 1 | 1 | - | no crash |
| 3 | `e88f5de` (fix 5) | `CP-17C` | **123** | **123** | 0 | 11.4 min | no crash |
| 4 | `6837d32` - master `3b895d1` merged | `CP-18C-ALL-KINDS` | 122 | 119 | 3 | 15.8 min | **crashed** (`wwlib.dll`) |
| 5 | `6837d32` again | `CP-18C-ALL-KINDS` | **122** | **122** | 0 | 11.1 min | no crash - **GREEN**, `CP-19C-LIVE-GREEN` |

**Run 1's seventeen, and what answered them** (each decided in `QUESTIONS.md`'s decision log, "the
indexed guest's first live runs"):

1. **Thirteen tests: "Store 'Corpus A' not found among 3 discovered index scopes".** The 2000-row
   discovery sample held `Outlook Data File(1941)` - the account-less profile's 20,000-item store -
   `tier@vm.invalid(59)` and `bystander@vm.invalid(1)`, and none of Corpus A's 160,006 rows; no
   address names Corpus A. `T2/LiveIndexScopes` adds the store-root listing as the third step. Run 2:
   all thirteen ran, and passed.
2. **`LiveFreshModeTests`**: the index served the arrival with its frontier at `16:02:34.0000000Z` for a
   send at `16:02:34.3804579Z` - whole seconds. Compared at that precision; run 2:
   `sweptLive=False indexCaughtUp=True inboxFindMs=3343`.
3. **`LiveDisconnectRecoveryTests`**: closing the parked window quit Outlook (D49's Office 2024
   finding), and the pin release then reconnected into it (`0x800706BA`). Released only on a live
   session now; run 2: "no live session left to release a pin on - Outlook quit as its last visible
   window closed (gone signal: quit event)", passed.
4. **`LiveFolderScopeTests.ApostropheInAFolderName`** asserted the zero-row guard's pre-G5 contract.
   Held to G5; run 2: "zero-row guard=spoke (the folder is new to the index)", passed.
5. **`Phase7LiveMcpToolShapeTests.Search_TopOne_OnHubStore`: 100 hits for a hub of 68 - a product
   defect.** Counted by store, tier, folder and class (run 2, then the diag run): 67 mail items, 12
   contact cards and **21 folder rows** (`kind:folder` - every folder of the hub, its root, Calendar,
   Quick Step Settings, the emptied subfolders in Deleted Items). `IndexRowFilter.IsFolderRow` drops a
   row of kind `folder` with no item segment (`e88f5de`, T1 `IndexRowFilterTests`). Run 3: passed, and
   the whole tier with it - **123 of 123, the indexed guest green on `CP-17C`.** Its checkpoint
   (`CP-18C-LIVE-GREEN`) was deleted again: the coordinator moved guest one to `CP-18C-ALL-KINDS`
   while it ran.

**What the brief asked to confirm.**

* **Q74 C3's PST half** - `LiveDecodeVerifyTests.ShortDecodedId_OpensAsTheItemItself_OnAPstStore`
  passed in runs 1 to 3: "short-id open on a PST: result=opened ... decoded=00000000CD4732829AAD7048B384708E60CA19F2241D2000
  opened=00000000CD4732829AAD7048B384708E60CA19F2241D2000" - the 24-byte id decoded from the index URL
  opens as the item itself on a PST. Its `TODO.md` item is gone.
* **The order-key tests with undated contacts (D62, D74)** - all three passed in runs 2 and 3. NULL
  collation measured under `DateReceived DESC`: the hub 103 rows, 36 undated (its 12 contacts and the
  folder rows above), **NULLS LAST**; the bystander 373 rows, 49 undated, NULLS LAST; Corpus A 500
  rows, none undated.
* **Corpus A's census inside the tripwire's time** - counted, never identified (4 folders measured, 0
  identified) and never swept (a declared bystander): baseline 543 / 643 / 1,114 ms (runs 1, 2, 4),
  post-run 597 / 509 ms; the whole post-run census 1,331 to 3,024 ms, every one `0 failure(s)`.

**Safety, every run:** the artifact sweep ran and every store ended at `taggedArtifacts=0` (Corpus A
and the bystander counted, not swept); the post-run census reported 0 failures; one PROVED NOTHING a
run - the retry-guidance check, which has no transient Outlook state to report on an idle guest.

**The three failures another agent saw here (coordinator heads-up).** A folder-path run staged its
suite onto `CP-17C`'s running Outlook - no graceful restart, no step 9a - and failed
`LiveMoveArchiveTests.MoveChain` ("NoDesignatedArchiveFolder", then five later hub checks),
`LiveSweepScopeTests.ControlledCorpus` (its self-sent mail never arrived) and the apostrophe test
(item 4). Here MoveChain passed in all five runs and in the diag run, which restarted the guest but
skipped 9a; ControlledCorpus in all five. Not reproduced under the procedure, whose graceful restart
the runner makes unconditional. **MoveChain's cause, found 2026-12-28:** the run that failed tested
`4ef644a`, which did not have `3f50c16` (a PST's Archive folder is recorded in block `0x800F`, F2 of
section 4.1e's table); every run that passed had it. The restart had nothing to do with it.

**Run 4 - Outlook crashed, in Word.** On the new base and the merged master, `OUTLOOK.EXE` died at
20:56:49 local inside `LiveDraftOptionsTests.NewDraft_Hub_SignatureOverride_BodyAboveTheSignature_OutsideTheSignatureBookmark`
- `Faulting module name: wwlib.dll, version: 16.0.17932.20996 ... Exception code: 0xc0000005 Fault
offset: 0x000000000007ba1a` - and the next two tests of the class failed on `0x800706BA` and
`CO_E_SERVER_EXEC_FAILURE` while it went. The guest-two crash (section 4.1e) faulted in `ntdll.dll` and
`OLMAPI32.DLL` and stopped when every COM child object was released; the signature path this test
drives captures and releases every Word object it touches. Run 5, the same commit from the same
checkpoint, did not crash. One crash in five full runs here, none in the guest-two runs since the
release fix; no dump was written (the guests do not keep any), which is the first thing to change.
*They keep full dumps since 2026-10-04 - section 4.6.*

**Green, and where guest one rests.** Run 5 is the indexed guest green on the merged master: 122 of 122,
artifacts 0, census 0 failures, no crash. Its checkpoint:

| Checkpoint | State |
| --- | --- |
| `CP-19C-LIVE-GREEN` (parent `CP-18C-ALL-KINDS`; taken with the guest running, 2026-10-03 21:35 local, by `Invoke-LiveTierOnGuest.ps1 -GreenCheckpoint`) | The green run's end state: `6837d32` staged (server, tools, suite, 30/60 settings), the hub as the run left it after its rebuild and sweep, Outlook as the suite left it |

**Guest one RESTS on `CP-18C-ALL-KINDS`** with the 30/60 settings staged (the runner leaves it so after
every run), not on the green checkpoint: `CP-18C-ALL-KINDS` is the base every agent's phase restores
(the coordinator moved guest one there during this work), and the green state is a run's end, with a
hub the next run tears down and rebuilds anyway. `CP-19C-LIVE-GREEN` is the evidence, kept beside it.
*Since Q130 (a) (section 4.5) the runner's default for guest one is `CP-20C-FROZEN-CLOCK` - a second
child of `CP-18C-ALL-KINDS`, taken three minutes after `CP-19C-LIVE-GREEN` and holding CP-18C's own state
frozen at its own instant; it was made as `CP-19C-FROZEN-CLOCK` and renamed the same evening so no two
checkpoints share a number.*

### 4.3 The build VM - `OutlookAI-Build`, 2026-10-03 (Q94, Q102), and built again from nothing 2026-12-31

**The machine that runs the non-live suite and the script self-tests**, so that nothing of either runs on the
maintainer's workstation. No Office, no mailbox, no sink, no network. `Testbed/README.md` section 1c is how to build it
and how to use it; this is what was measured on the way.

**The second build**, 2026-12-31, by the lines of that section from a fresh clone of the repository, beside the first and
under a name of its own, `OutlookAI-FreshBuild`: from the answer file to `CP-01-WIN-CLEAN` 10 minutes, the SDK and the packages
9, the restart and the base checkpoint 2 and a half. It is Windows 11 Pro 10.0.26200 with SDK 11.0.100 alone. The first run on
it was the whole one, and passed: 8,632 tests, 876 of them again in W. Europe, 52 self-tests, in 16 minutes, with 2,268 MB of
the 6,144 free at the lowest.

**Why its build is as it is, from the first one:**

* **Fixed memory.** `New-VM` had made it dynamic, 512 MB to 1 TB; `New-TestbedVm.ps1 -StaticMemory` fixes it at creation.
* **`Set-ExecutionPolicy -Scope Process Bypass`** in every PowerShell Direct session: a fresh Windows runs no script at all.
* **`-CompleteInstall` reads back by name and asks again.** Its first real run refused twice over what was right: a VM object
  fetched before the discs came out still listed both, and `Get-VMSnapshot` straight after `Checkpoint-VM` did not list the
  new checkpoint yet.
* **The restart between the SDK and the checkpoint** takes 26 s and quits no Outlook, for there is none.

**How each verdict of the runner was proved on it**, 2026-10-03, with commits made for it:

| What was put to it | What came back |
| --- | --- |
| a commit whose result was known, on master and on a branch | PASS, exit 0, the counts of the workstation to the test: 3,005 at `35c152c`, 3,346 at `0a7fc7d` |
| a test that fails | FAIL, exit 1, the test and the first line of its message in the summary |
| a commit that does not compile | BUILD, exit 2, the compiler's lines in `vm\build.out.txt` |
| a package the VM's feed lacks | the guest names it, the host brings it, and the run passes |
| two callers at once | the second waits, says who holds the VM, and then runs |
| a lease taken by hand | held back until its time was up, then INFRA, exit 3, the VM untouched |
| a caller killed part-way | the run's janitor restores the checkpoint and saves the VM 22 s after the kill, and gives the lease back |
| the run's log, or one of its results, held open by another program | FAIL, as its tests said. Until then the runner had called such a run "not tested" |

**What decides a run's verdict.** The guest's `run.json` and the suite's TRX file, wherever they came back: in the
guest's zip or, when it left none, read one at a time with sharing. An error on the host's side after that is a note
beside the verdict, never the verdict; a log or a file something else holds is waited out, not taken for a failure; and a
TRX file from a run that stopped part-way counts for the tests it shows failing, never for a pass. INFRA, exit 3, is left
for a run from which neither came back.

**About 200 tests take an "Outlook is not running" branch** through `ComGateway.IsOutlookRunning` and the installer mutex
here, and may take the other on the workstation. Both pass. The suite runs in session 0, over PowerShell Direct: nothing in
it needs a desktop. Its lowest free memory was 2,998 MB of the 6,144.

**Three Hyper-V behaviours the runner rests on, measured here.** A checkpoint applied to a RUNNING VM resumes it at once
from the checkpoint's state (Running to Running, 9 s); so the runner, ending a run, restores the base and then saves it -
restoring alone would leave it running and holding its RAM. A `VirtualMachine` object keeps the state it was read with and
has no `Refresh()`, so every wait re-reads the VM by name. And a running checkpoint's memory is stored sparse: 1.6 GB for
6 GB.

### 4.3a The build VM in UTC - `OutlookAI-Build`, 2026-10-03 (Q126 (a))

**The suite runs in a zone other than the workstation's**, since GitHub's UTC runners, which had found a test that only
passed outside UTC (Q95), went with CI. No test failed on the first run in UTC. What UTC cannot do is stand in for
W. Europe: a test that uses the machine's own zone as the "other" one proves nothing where that zone is UTC, so since Q144
such a test runs a second time in W. Europe (`Testbed/README.md` section 1c).

**What sets it and what holds it.** `Set-TimeZone -Id UTC` before the base checkpoint, and a restart after it, because a .NET
process keeps the zone it started with. Windows' own automatic time zone service (`tzautoupdate`) is off, so nothing on the
machine sets it back. Windows keeps the zone on the disk and in the saved memory alike, and the runner refuses a guest that
reads otherwise: its identity check asks for `(Get-TimeZone).Id` beside the computer and the account, and `Get-GuestRefusal`
turns anything but `testbed.json`'s `buildVm.timeZone` into INFRA, exit 3, before a byte is copied in. `-SelfTest` holds that
value equal to the runner's `$BuildVmTimeZone` and checks the refusal, `GMT Standard Time` included - the zone that reads
like UTC and keeps British summer time.

### 4.4 The Exchange VM - `OutlookAI-Exchange`, 2026-10-03 (Q108 to Q111, Q113 (b), Q116 (a))

**Why this section exists.** The fourth machine: ONE real Microsoft 365 mailbox, its bystander since 2026-10-08,
cached and indexed, so that the live tests needing an Exchange profile leave the maintainer's
workstation, whose Outlook holds far more critical mailboxes (Q108). `Testbed/README.md` section 1d
is the procedure, 4e the run; this is the record of the build-out, every step from the committed
scripts. It has internet (Q111) and no PST, no sink, no population. Raw logs: `.work\exchange-vm\`
of the worktree that built it.

**The build, 2026-10-03, in the order it ran** (times local, UTC+2):

1. 19:21 - `New-AnswerFile.ps1`, then `New-TestbedVm.ps1 -Execute -Start` with its own disk folder,
   4 vCPU, 8 GB static, no switch. 19:27:39 first logon `DONE`; `-CompleteInstall` ejected both discs,
   took `CP-01-WIN-CLEAN` and deleted the answer ISO.
2. The Default Switch connected; `outlook.office365.com:443` reachable. Windows Update policy
   `NoAutoRebootWithLoggedOnUsers` 1 with `AUOptions` 4 - which does not keep Windows from restarting it
   (section 4.23).
3. Office from `.work/office-odt/Testbed.xml`, unchanged, online: 2.3 min, 16.0.17932.21000. The
   configuration file deleted from the guest; first-run suppression `-Execute` and `-Verify`, 13 OK.
   `CP-02-OFFICE-INSTALLED`. The licence read after Outlook's first start: `VOLUME_KMSCLIENT`,
   out-of-box grace, 30 days - no KMS host reachable, nothing activated.
4. Outlook's first start, NOT elevated, no profile: its "Email Account Setup" dialog; the address
   typed, the Microsoft sign-in's password page (a WebView in an `ApplicationFrameWindow`, UI Automation
   ids `i0118` and `idSIButton9`), the password typed from the host - no MFA page that time -, then
   "Sign in to all apps and websites on this device?" answered "No, this app only", then Outlook's
   "Account successfully added", its Outlook Mobile box cleared and Done, the last three through MSAA:
   Outlook's NetUI shows the managed UI Automation client a pane and nothing in it. First by hand with
   scratch helpers, then as the committed `host/Invoke-ExchangeSignIn.ps1` from `CP-02` again: 2 min
   51 s, `SIGNED-IN` - profile `Outlook`, account type Exchange, `ExchangeConnectionMode` 700, the
   store `IsCachedExchange` and `IsInstantSearchEnabled`. `dsregcmd`: AzureAdJoined NO, WorkplaceJoined NO.
5. `Set-OutlookIndexingDisabled.ps1 -Verify`: `INDEXED`, about 180 rows under `bystander@exchange-vm.invalid($65e0d53e)`.
   The mailbox is small: 25 mail folders, 5 mail items (Inbox 1, Sent Items 2, Deleted Items 2).
   `CP-03-EXCHANGE-SIGNED-IN`.
6. The suite staged from the branch's commit (`Install-DotnetSdk.ps1 -Execute`: `TEST-READY`), the
   settings rendered (`machineProfile` `ExchangeGuest`).
7. The read-only runs below; `CP-04-SUITE-READONLY-RUN`.

**The read-only runs.** Every one through `guest/Register-InteractiveTask.ps1 -RunLevel Limited`, opted
in for `OAI-EXCHANGE`, against the one Outlook, unelevated. The count tripwire, on every run:
`watch soundness: 0 declared bystander(s), 1 store(s) this census can fail on` - the hub, censused
item by item because the machine is read-only - and afterwards `0 failure(s), 0 note(s)`.

| Run | Filter | Result |
| --- | --- | --- |
| A | the Exchange VM's filter, branch at `0c1dad7` | 1 of 1: the short decoded id rejected, `0x80040107` |
| B | every `Writes=Nothing` test outside `DelegateStore`, to learn which make sense on Exchange | 49 run, 29 passed, 20 failed - every failure but one a test that needs what this VM does not have: the hub population and its attachments, its probe term and subject-only probe (null), a PST, three stores, 25 mail hits, mail in the last 30 days or over 100 KB, or the add-in, which this VM does not have (`LiveHealthTests` reads its tuning state without declaring `AddInRegistry`). The one that is about Exchange: `RoundTrip_SearchThenRead_TenHitsAcrossStores` read 9 hits and then met one whose item is no longer in its folder - an index row for an item gone since (the product's message says so), on a live mailbox where Outlook prunes its own sync logs |
| C | the Exchange VM's filter, with the two tests below added | 3 of 4: `T2/LiveExchangeStoreHashTests` and the short id pass; `T2/LiveExchangeHubArtifactTests` FAILS on one item tagged `[OutlookAI-McpTest]` in Sent Items |
| Q99 | the same filter, on a LOCAL-ONLY merge of `q99-name-encoding-followup` (`a6f4371`) with this branch, which the one-mailbox VM needs to run at all | 3 of 4: `T2/LiveExchangeFolderPathTests` PASSES - 40 folders walked, 16 nested paths at depth 2 each resolved to itself, and a missing child answered NotFound with one place to build: Exchange answers a missing folder name with MAPI_E_NOT_FOUND. The gate for that branch holds. The artifact count fails as in C |

**The Object Model Guard, met at 21:01.** After `CP-02`'s proof run the VM was restored to `CP-04`,
and the next run from the branch's head refused twice: the baseline census timed out at 300 s with two
folders measured. A COM read hung as well. Outlook's windows, read by title and class only: six
"Microsoft Outlook" dialogs stacked on its disabled main window, each the guard's "A program is
trying to access email address information stored in Outlook" - Defender's signatures were the
image's, 381 days old, and Security Center reported them out of date (`productState` 0x061110).
`Update-MpSignature` (26 s) brought it to 0x061100; the six prompts were answered Deny through their
own `WM_COMMAND`, the hung calls failed, and the same run then passed as in C - 2 of 3, the leftover
failing, the tripwire clean. `host/Invoke-ExchangeSignIn.ps1 -Mode Preflight` now does that before
every run.

**Q113 (b), measured:** `outlook_health`'s row for the cached Exchange store reads `matchedBy=storeHash
matchedInput=profileMappingSignature inLocalIndex=True`, index root `bystander@exchange-vm.invalid($65e0d53e)`,
`storesNotInProfile` 0. Outlook hashes the profile's `PR_MAPPING_SIGNATURE`, as Microsoft documents,
so for a cached Exchange store the name fallback did not decide anything. One store, one profile, one
measurement: a delegate store's row and a second profile are untested here. **The name, measured 2026-12-16 and
2026-12-28** with a second account beside it: both mailboxes, types 0 and 4, stand in the index under the name Outlook
shows for them. So since 2026-12-28 an Exchange mailbox is tied by its name and its hash together like any other store,
the name fallback and `storeHash` are gone, and `T2/LiveExchangeStoreHashTests` holds the hub's row to
`matchedBy=nameAndHash`. Still not measured: whether the mailbox's top folder always has that name too (either will do),
and a shared mailbox's row; the test prints both, without a name.

**The leftover in Sent Items.** One item whose subject carries `OutlookAI-McpTest`, found by the
read-only count; nothing this VM ran created it - the census identifies the same items before and
after every run. It is test data, so under the maintainer's rule (Q129 (a)) it must go; on this
read-only machine nothing removes it, and nothing will by hand. On 2026-11-18 a tested one-off moved it
to the bystander's Deleted Items, after the maintainer had confirmed it by its EntryID (Q138, section
4.4a); its purge from there waits for his decision.

**Phase 2 - PROPOSED 2026-10-03; BUILT 2026-10-08 for the test account (section 4.4a), never for this
mailbox, which has been a read-only bystander since.** What writing in this real mailbox would rest on, each
part in code. Nothing below is built; the maintainer decides first.

1. **The rule (Q129 (a))**: tests create, change and delete only their own tagged items, and remove
   every one of them; no untagged item is touched, lost or buried.
2. **A recipient allowlist in code (Q110)**: every outgoing address - To, Cc, Bcc, a reply's and a
   forward's - must be the hub's own address, or the run refuses before the item is saved: a new
   `RecipientAllowlist` asked by `LiveOutlookTestMailer` before every save and send, and by the stdio
   client before every write-capable tool call whose arguments name a recipient. Reply-all, replies
   to real mail and forwards are refused unless the source item is a tagged item of this run.
3. **Writable only as an Exchange guest with the allowlist**: `LiveWriteAccess` would let
   `ExchangeGuest` write in the hub alone, and only while that allowlist is armed; the hub stays
   censused item by item, with the run's own tagged items the only departures and arrivals the
   tripwire accepts: a departure of an UNTAGGED item fails, an arrival is noted - real mail arrives.
4. **Every item tagged twice**: the subject tag and a run marker - `[OutlookAI-McpTest]` plus the
   run's id - and every created item's EntryID recorded the moment it is saved (the allowlist the
   sweep deletes by: EntryID AND ordinal tag, both required).
5. **Self-sent mail**: a send is addressed to the hub itself; its Sent Items copy and the delivered
   Inbox copy both carry the tag and the marker and are both swept; the sweep waits for the delivery
   (the existing stable-zero wait) so no copy lands after it.
6. **Purged, not left in Deleted Items**: the sweep deletes each item, then deletes that copy again
   from Deleted Items, so no test mail lingers in a folder the owner reads. Exchange then keeps it in
   the hidden Recoverable Items folder for its retention period (14 days by default) - out of the
   owner's sight, and nothing a test touches.
7. **The sweep's folders**: Drafts, Inbox, Sent Items, Outbox, Junk Email, Deleted Items and the Sync Issues
   subtree (Conflicts, Local Failures, Server Failures), plus the test folders it created,
   deepest first - the existing `HubSweepFolderIdsWithArchive` set.
8. **Populations**: created per run, under the run marker, and removed at the end - never kept in
   the mailbox between runs.
9. **An aborted run**: the next run's preflight counts tagged items; with any present it refuses to
   start until the leftover sweep - by tag AND marker of a recorded run, never by a subject pattern -
   has removed them.
10. **Never**: an untagged item touched, a deletion by subject pattern, a send to anyone but the hub.

**Which writes can move to the shared test mailbox once it exists (Q110) - read from the product's
code on 2026-10-03, to be confirmed on it.** `new_draft` creates the draft with `Items.Add` in the
SENDING ACCOUNT's Drafts and pins `SendUsingAccount` from an Account object
(`OutlookComSession.TryCreateNewDraft`); a shared mailbox reached through the account is a delegate
store, not an account, so new drafts - and `update_draft` and `discard_draft` on them - stay in
the real mailbox's Drafts. `send` sends from the account, so its Sent Items copy stays in the real mailbox's Sent
Items, and under the recipient allowlist the delivered copy lands in the real mailbox's Inbox. `reply_draft`,
`replyall_draft` and `forward_draft` pin the account whose delivery store holds the source item and
save "into that store's Drafts" (`TryCreateDerivedDraft`): for a source item in the shared mailbox no
account has that store, `SendUsingAccount` is left to Outlook, and whether the draft then stays in the
shared mailbox's Drafts is exactly what the first run there must read. `move_mail` and `archive_mail`
move items wherever they are, so a population built in the shared mailbox can stay there.
`manage_signature` writes no mailbox at all.

### 4.4a The test account - `OutlookAI-Exchange`, 2026-10-08 and 2026-11-17 (Phase 2 built for it, Q137)

**Why this section exists.** On 2026-10-08 the maintainer added a dedicated Microsoft 365 account, the
test account, in his words *"the account you can use extensively for tests. Add it to ... the test
VMs."* This section records how it joined the Exchange VM,
what the Phase 2 write-safety design of section 4.4 became once it was built for that account, what the
write runs found, and the session of 2026-11-17 after the VM had stood saved for 40 days.
`Testbed/README.md` sections 1d and 4e are the procedure.

**Only the Exchange VM.** The account is NOT added to `OutlookAI-Indexed` or `OutlookAI-Unindexed`, by
decision: they are offline by design (AGENTS.md, Dependencies; Q111 is the Exchange VM's alone) and run
on frozen clocks (Q130 (a)), and a Microsoft 365 sign-in needs the internet and the real time - a token
checked against a clock frozen days back fails, and a mailbox that syncs would age the frozen data.

**The roles (Q137, settled by the maintainer 2026-10-11).** The test account is the writable hub;
the Exchange VM's mailbox is a read-only bystander, watched by the count tripwire and written by
nothing -
with one exception the maintainer decided on 2026-11-17 (Q138 (c)): its one leftover tagged item from
the workstation years, in Sent Items, goes by a one-off tested helper once he has confirmed its id.

**The addresses come in at run time (Q189, 2026-11-17).** Neither mailbox's address is in this
repository. `Testbed/testbed.json` names each account by a placeholder under the reserved `.invalid`
domain - `hub@exchange-vm.invalid`, `bystander@exchange-vm.invalid` - beside its role and its
`credentialFile`; the address is that gitignored credential file's
`account` field, read on the host at run time, with nothing decrypted for it:
`Testbed/host/New-LiveTestSettings.ps1` puts it into the VM's rendered live-test settings, and
`Testbed/host/Invoke-ExchangeSignIn.ps1` signs in by role (`-Account hub`). Probes on the guest take the
hub from the staged settings file. The guest's Outlook is the cross-check: before every baseline
`T2/LiveMailboxIdentity.cs` refuses the tier unless an account signed in there carries the name the
settings give the hub and delivers to that store, and every watched store is there exactly once.

**The design as built (2026-10-08).** Profile `ExchangeTestAccount`: in-process writes only to the hub
(`StoreWriteAllowlist`, no identity grant); every address a test hands to Outlook, in-process
(`LiveRecipientGuard`) or through the MCP server (`T3/StdioHubOnlyGate`), is the test account's own,
its plus addresses, or an unresolvable name carrying the run marker; every item a run makes carries the
tag and the run marker, which the host records in a ledger before the suite starts
(`C:\OutlookAI-Testbed\exchange-runs\ledger.jsonl`); a reply, send, move, archive, discard or open
touches only the run's own tagged items in the hub; the sweep deletes by recorded marker and tag, from
Drafts, Inbox, Sent Items, Outbox, Deleted Items, Junk Email, the Sync Issues subtree, Contacts and Calendar, test folders
deepest first, and never by a subject pattern; an aborted run's items go with the next run, whose
ledger hands it the marker. Since 2026-12-28 the sweep does the same in the mailbox as the server holds
it, which that VM's Outlook does not show (`T2/ServerCopySweep.cs`). Populations are not kept: a test seeds what it needs and the sweep removes
it - a permanent tagged population would read as a leftover to every zero-artifact proof.

**The automapped second entry (measured 2026-10-08 and 2026-11-17).** Exchange maps the test mailbox
into the profile a second time, as an online entry named by the test account's display name
(`ExchangeStoreType` 1) under the real mailbox's account, through that mailbox's Full Access. Its
`PR_STORE_RECORD_KEY` and the mailbox DN in its StoreID equal the test account's own cached store's and
differ from the real mailbox's. It stays
(decided on the maintainer's behalf, 2026-12-28): the product lists and searches the two entries once
(decision 207 (b)), and this is the one place where that is seen on a real mailbox. The two entries are
one test mailbox, writes are allowlisted by the test
account's identity, nothing is ever written through the online entry, and the tripwire never counts
one mailbox as two stores. `T2/LiveMailboxIdentity.cs` proves that before every baseline and refuses
the tier otherwise.

**On a new machine the online entry comes first (measured 2026-12-31).** Exchange adds it as soon as the real mailbox is
signed in, before the test account is added, and the profile lists its stores in the order they came: the value
`01023d00` of its section `9207f3e0a3b11019908b08002b2a56c2`, sixteen bytes a store. Both entries have one StoreID, and
`Account.DeliveryStore` of the test account gave the first of them: type 1, not cached, though that account's own cached
mailbox was there as well, as type 0. A restart did not change it. With the online entry last in that value, written with
Outlook closed, the next start gave types 0, 4 and 1, as section 4.9 found them on the machine of October 2026, the test
account delivered to its own mailbox, and Outlook left the order as it was. `guest/Set-OutlookStoreOrder.ps1` does it.
Outlook had crashed 17 seconds into its first start with both accounts, before the order was right (`mso20win32client.dll`
of 16.0.17932.20884, exception `0x1e5c03c5`), and in none of the three starts after that; whether the order had to do
with it is not known.

**2026-11-17, after 40 days saved.**

| What | Found | Done |
| --- | --- | --- |
| PowerShell Direct | "The credential is invalid": `vmadmin`'s password had expired on 2026-11-14 (42-day default; the answer file never set "never expires") | set never to expire from the console; the build VM's own fix went to the VM-pool stream |
| The .ost files | older than the server: run 3 of 2026-10-08 had restored `CP-06` after two write runs | set aside (`guest/Reset-OutlookOfflineStore.ps1`), rebuilt from the server; checkpoint `CP-07-TEST-ACCOUNT-READY` |
| Windows Search | keeps the set-aside .ost's roots beside the new ones: two roots per store, the same folder paths | recorded for the folder-id stream (Q132) |
| Office | 30-day activation grace past; every windowed start raised the Activation Wizard before the Explorer | `guest/Start-OutlookUnelevated.ps1` closes it and the runner records it (`Testbed/MEDIA.md`) |
| Object Model Guard | prompted when Outlook started 38 s and 79 s after a boot, not 2 and 8 min after | the runner starts Outlook here no sooner than 240 s after a boot |
| The add-in (Q140 (b)) | `ADDIN-READY`, 8 of 13 tuning values, the five Cached Mode policy values left to an administrator | checkpoint `CP-08-ADDIN-READY`; `AddInRegistry` no longer left out |

**The measurements of 2026-11-17** (each through a committed probe with a self-test, the test account
only):

- **Q147 R0-R2** (`guest/Measure-SignatureRoaming.ps1`): Office LTSC 2024 ProPlus2024Volume x64
  16.0.17932.21000, channel `Production::LTSC2024`, updates off; licence status 5. No signature setting
  set anywhere, no signature folder. R1: the classic Signatures and Stationery dialog - no account
  selector, no "Signatures on this device"; File > Options is disabled here, so "Store my Outlook
  settings in the cloud" could not be read; the testbed's own policies turn Office's connected
  experiences off (`disconnectedstate` 2), which may bear on any cloud feature. R2: no
  `ApplicationDataRoot` in the test mailbox, neither in the offline copy nor on the server (read through
  the online entry).
- **Q132** (`guest/Measure-ExchangeIndexIds.ps1`): DOES NOT WORK for a cached Exchange store. Every
  folder's own index row carries the .ost's node id in `System.ProviderItemID`; the 46-byte folder id
  holds no such number, the record key is the long-term id, and the node ids change when the .ost is
  rebuilt (16 of 21 folders differed between the old and the new root).
- **Q145** (`guest/Measure-OfflineWindow.ps1`): the months are property 0x6649 and
  the days 0x665A (PT_LONG, value names `00036649` and `0003665a`), in the account's own Exchange provider
  section of the profile - the one that holds the account's address - always written as a pair. The
  slider has positions 1 to 11, labelled exactly as Microsoft's eleven windows: 3 days (0, 3), 1 week
  (0, 7), 2 weeks (0, 14), 1 month (1, 0), 3 months, 6 months, 1 year (12, the starting value), 2 years,
  3 years (36), 5 years (60), All (0, 0). 36 and 60 set in the UI read back as 3 and 5 years after an
  Outlook restart. 0x6649 = 0 written with Outlook closed read back as All. The pair (3, 0) written while
  Outlook RAN - the add-in's own case - was not overwritten when Outlook quit, and the next start showed
  3 months; whether a running session applies it before a restart was not measured. The test account
  only; the real mailbox's 0x6649 stayed 12 throughout; the VM went back to its checkpoint afterwards.
  Since 2026-12-30 every ordinary live run there writes All the same way for its own length and takes it back
  (section 4.23).
  Since 2026-12-28 OutlookAI Settings writes this pair and the box "Download shared folders" (bit 0x800 of
  0x6601, read as 0x984 on the test account) for accounts that exist. `T2/LiveAccountCachedModeTests` measured
  both on the test account on 2026-12-29: 5 years and the box off, written while Outlook ran, stood in the profile and in
  Outlook's own dialogs after its restart, and so did the old 1 year and the box on after the next one.

- **Q147 R3** (2026-11-17, under Q161 (c); Q194 still open, so option (a): the testbed's
  connected-experience policies left as they are). The test account signed in to Outlook on the web in
  an InPrivate Edge window through `host/Invoke-ExchangeSignIn.ps1 -Mode OwaSignIn` (no code asked for;
  "Stay signed in?" No), and at 18:09 the signature `OutlookAI-McpTest-Roam1117` - one marker line and a
  24x24 image - was created there and made the default for new messages, replies keeping none. Outlook
  on the web showed its one-time "Your privacy matters" notice first. Read with
  `guest/Measure-SignatureRoaming.ps1` at +1 min, +15 min, +1 h and after a graceful Outlook restart
  (whose start closed the activation wizard once): every reading the same as R0 - no signature folder or
  file, no default for any account or in MailSettings, and the classic dialog with no account selector,
  no "Signatures on this device" and no "(address)" copy. **LTSC 2024 16.0.17932.21000 brought the cloud
  signature down neither within an hour nor across a restart.** That is what OutlookAI's evidence rule
  assumes for perpetual Office: roaming only where Outlook's own copies show it. R2 did not see the
  signature on the server either, while it existed: the object model's folder list does not reach where
  Outlook on the web keeps it, so R2 says nothing about the server side, and the morning's R2 is no
  evidence of an empty mailbox. Then the signature was deleted in Outlook on the web (after a reload the
  page showed "No signature yet" and no default for new mail or replies), R0 to R2 read as before, the
  test account signed out (`-Mode OwaSignOut`, 19:21, every InPrivate window closed), and the VM went
  back to `CP-08-ADDIN-READY` with the next live run. The draft check of the plan was not run: with no
  local copy and no default in the profile, Outlook had nothing to put in a draft. What stays open is
  the confound: whether "Store my Outlook settings in the cloud" or the connected-experience policies
  kept the copy away could not be read, because Options is disabled past the activation grace (Q194).

- **Q147 R3 again, with Office's online features allowed (2026-11-18, Q194 (b)).** The maintainer's
  order: the four connected-experience policy values the testbed sets - `disconnectedstate`,
  `usercontentdisabled`, `downloadcontentdisabled` and `controllerconnectedservicesenabled`, each 2,
  under the user's `Software\Policies\Microsoft\office\16.0\common\privacy` - removed on this VM
  first, `sendtelemetry` 3 kept, then R3 by the same procedure. One more thing differed from the first
  run, and this run does not separate it: Office was inside its grace, re-armed that morning (decision
  206 (a)), where on 2026-11-17 it was past it. Local times (UTC+1):

  1. 03:46 the four values removed over PowerShell Direct; Windows restarted
     (`host/Restart-Guest.ps1 -Execute`), Defender brought current, Outlook started NOT elevated 240 s
     after the boot - no activation wizard - and both accounts read `SIGNED-IN`.
  2. 03:54 to 04:00, R0 to R2 before anything was made: no signature setting anywhere, no signature
     file, the classic dialog with no sign of roaming; File > Options enabled, inside the grace, and
     "Store my Outlook settings in the cloud" offered and **on** - the probe reads that checkbox's state
     since this run; R2 no `ApplicationDataRoot`, as before.
  3. 04:00 the test account signed in to Outlook on the web (`-Mode OwaSignIn`: no code asked for,
     "Stay signed in?" No). Settings > Account > Signatures read "No signature yet"; Add signature:
     `OutlookAI-McpTest-Roam1118`, one marker line and a 24x24 picture (Insert > Pictures, through
     Edge's file chooser), "Set default for new messages" on and replies off; saved at 04:22:09. The
     page then listed it as the default for new messages, and "(No signature)" for replies.
  4. Meanwhile Outlook on the desktop had put up "Your privacy matters", an informational notice -
     "Your organization has given you the ability to use optional cloud-backed services" - with one
     Close button; the policy values had kept it away until then. Closed with that button at 04:25:26.
  5. **04:25:31 the signature was in Outlook**: `OutlookAI-McpTest-Roam1118 (<address>).htm` (537
     bytes, the picture inside it as a `data:` URI, no picture folder) and `.txt` (118 bytes) in the
     signature folder - the `<name> (<address>)` copy classic Outlook keeps of a roaming signature -
     and the test account's own "New Signature" set to that name. "Reply-Forward Signature" stayed
     unset, MailSettings untouched, and the bystander's account had nothing. R1 read roams=True from
     those copies, although the classic dialog itself still showed no account selector and no
     "Signatures on this device"; R2 still saw no `ApplicationDataRoot` through the object model.
  6. The same at +15 min (04:37) and +1 h (05:22), and after a graceful restart of Windows and Outlook
     (05:25 to 05:33): the two files unchanged, by hash, and the default still set.

  **So Office LTSC 2024 16.0.17932.21000 does roam signatures, once the testbed's connected-experience
  policies are gone**: the copy arrived about three minutes after the save, 5 s after Outlook's privacy
  notice was closed, and stayed across a restart. Whether the policies alone kept it away on 2026-11-17,
  or the expired grace as well, this run cannot say. OutlookAI's evidence rule for perpetual Office -
  roaming only where Outlook's own `<name> (<address>)` copies show it (Q152 (a)) - reads this account
  as roaming, from exactly those copies. The draft check of the plan was not run: before it could be,
  another stream's lease took the VM, and its restore of `CP-09-OFFICE-REARMED` put the policies back
  and took the local copies away.

  **The variant that separates the two (2026-11-18, 06:27 to 06:32).** That restore left the signature
  in Outlook on the web and the policies in place, with the grace still running. The next run started
  Outlook on .ost files freshly downloaded from the server, and both accounts read connected (mode 700).
  At 06:32 Outlook had no copy of the signature and no default for it, and its Options' General page no
  longer offered "Store my Outlook settings in the cloud" at all - 75 named controls, against 78 without
  the policies. **So it is the connected-experience policies that keep roaming signatures away on this
  Office, not the expired grace**: they take the cloud-settings option itself away. A second reading at
  06:35, eight minutes into the connection, was the same.

  **The cleanup.** The signature was deleted in Outlook on the web at 06:43:59 (Delete signature, then
  OK on "Delete the signature?"); after a reload the page read "No signature yet", and both defaults
  "No signature yet". The test account signed out (`-Mode OwaSignOut`, 06:46, every InPrivate window
  closed), and R0 to R2 read clean at 06:47: no signature setting for any account or in MailSettings, no
  signature file, roams=False, no `ApplicationDataRoot`. The VM went back to `CP-10-SDK11`, the
  checkpoint the other stream had built on `CP-09-OFFICE-REARMED`, at the end of the session.

**The live runs of 2026-11-17** (`host/Invoke-LiveTierOnGuest.ps1 -VMName OutlookAI-Exchange`; results
in `.work\guest-live-runs\<run>\` of the branch's worktree).

| Run | Revision | From | Total | Passed | Failed | Suite | Outlook |
| --- | --- | --- | --- | --- | --- | --- | --- |
| 1 | `fa43e1f`, master `6fa9b6e` merged | `CP-08-ADDIN-READY`, both .ost files set aside | 87 | 35 | 52 | 4 m 59 s | started by the run; the activation wizard closed once |
| 2 | `3022aba`, the addresses read at run time | carried forward | 1 (`LiveDraftTests.NewDraft_Hub_LandsInHubDrafts_...`) | 0 | 1 | 20 s | already running, no dialog open |
| 5 | `c0d0951`, `Writes=Nothing` only (decision 206) | `CP-08-ADDIN-READY`, both .ost files set aside, the search index rebuilt | 25 | 23 | 2 | 49 s | started by the run; the activation wizard closed once |
| 6 | `9d79720`, master `51534e6` (folders and stores by ID) merged, `Writes=Nothing` only | carried forward | 28 | 23 | 5 | 1 m 15 s | already running |
| 7 | `c34457f`, the write filter narrowed to `LiveDraftTests.NewDraft_Hub_LandsInHubDrafts` (decision 206 (a)) | carried forward: Office re-armed, Windows restarted | 1 | 1 | 0 | 19 s | started by the run; no activation wizard |
| 8 | `68e9031`, master `b2fc0f7` merged - the write filter again | carried forward | 106 | 95 | 11 | 19 m 44 s | already running |
| 9 | `f89c2ba`, `Requires=ConfirmedLeftover` (Q138) | `CP-10-SDK11`, both .ost files set aside, the search index rebuilt | 1 | 0 | 1 | 32 s | started by the run; no activation wizard |
| 10 | `9bed2b8`, `Requires=ConfirmedLeftover` (Q138) | carried forward | 1 | 0 | 1 | 1 m 35 s | already running |

Both runs left no tagged item behind (run 1 swept every store to zero; run 2 created nothing), the
count tripwire found no change outside the test account, Outlook did not crash, and the mailbox
identity check passed - in run 2 on settings whose two addresses `New-LiveTestSettings.ps1` had read
from the credential files at render time (Q189 (b)), checked against the guest's own Outlook (Q189 (d)).

**Why 52 failed, by cause:**

- **Outlook creates no item through its object model any more (41 tests, and most likely a 42nd).** 30
  failed at `MailService.NewDraft`, `COMException 0x80004004` (E_ABORT) before anything was saved, and
  11 at the test helper's `Application.CreateItem`, "The operation failed."; `Phase5LiveMcpToolShapeTests`'
  `KeyNotFoundException` follows from a draft that was never made. Every test that only reads passed.
  Run 2, one draft test with Outlook already running and no dialog open, failed the same way. Office
  here reports `---NOTIFICATIONS---` and error `0xC004F056`: it was never activated (no KMS host is
  reachable) and its grace ran out about 25 days after the install of 2026-10-03 (`Testbed/MEDIA.md`).
  On 2026-10-08, inside that grace, the same tests created and removed their items on this VM, and the
  frozen guests stay inside theirs (Q130) - this VM cannot, because Microsoft 365 needs the real time.
  So the expired grace is the most likely cause; it is not proven, because no item was created by hand
  to try it (AGENTS.md, Mailbox Safety rule 1). Microsoft documents notifications, not lost functions,
  for an unactivated volume edition. Proven on 2026-11-18 by decision 206 (a), below: after one re-arm
  the same draft test made its draft, and a whole write run made every item it tried to.
- **No index scope for the test account (6).** After the day's set-asides the catalog held more than
  one root under each mailbox's name - the run's sample found three for the real mailbox - and the
  scope finder, which never guesses between two roots of one name (`T2/LiveIndexScopes.cs`), found
  none for the test account. A run carried forward keeps those roots too. Since then the runner has
  Windows Search rebuild its catalog after a set-aside and waits for exactly one root, with rows, per
  indexed store (`guest/Reset-OutlookOfflineStore.ps1 -ResetSearchIndex`, `-WaitForIndexRoots`).
- **`LiveHealthTests.Health_OnThisMachine_ReportsOkWithFullDetail` (1):** `outlook_health` says `degraded`
  because the automapped online entry has no index - true of that entry, and settled
  since by decision 207 (b): the product lists and searches the two entries once.
- **Three more**, not analysed past their messages: `LiveFolderScopeTests.UnresolvedFolderPath_...` and
  `LiveMailServiceTests.Thread_IndexPath_AndComFallback` read index state the failed seeds left behind;
  `LiveDisconnectRecoveryTests.OutlookExit_..._GatewayReattaches` quit Outlook, whose next start at
  19:45 left the Activation Wizard open with no Outlook window, found there at 19:49.

**Run 5: the selection while decision 206 is open.** Runs 3 and 4 (`f775643`, `db40972`) tried a
first form of the index step, which recorded the roots before the set-aside and waited for a new one
per store: run 3 stopped before its tests, because Windows Search refused queries 20 s after the boot
(`0x80041820`), and run 4 found the new roots at once and still failed the same six scope tests - the
old roots stayed beside them. Run 5, with the catalog rebuilt from nothing, passed all six, and 23 of
the 25 tests that write nothing. Its two failures: `LiveHealthTests.Health_OnThisMachine_ReportsOkWithFullDetail`,
the automapped entry (a question to the maintainer), and
`LiveMailServiceTests.Thread_IndexPath_AndComFallback`: the thread's one index member could not be
opened by subject and time by either route (`NoSubjectTimeMatch`), on a catalog rebuilt minutes before,
so not a stale row - a question for the product's open-by-index path, not analysed further here. Five
tests proved nothing for want of data on this machine: an index frontier younger than its UTC offset,
an indexed mail with an attachment in the first indexed store, and a resume token from an exhaustive
scan of the empty hub.

**Run 6: folders and stores by ID on a real Exchange mailbox (2026-11-18).** Master's change to folder
and store IDs (Q131-Q136) had reached Exchange through T1 and the Q132 measurement only, so the branch
added three tests that write nothing (`T2/LiveExchangeFolderIdTests.cs`). What they and the rest found:

- **The 66-character IDs hold.** `list_folders` for the test account's `storeId` gave 74 folders, every
  ID 66 characters of kind X, each reading back to a 46-byte entry id.
- **One `storeId` names two stores.** The test account's mailbox is in the profile twice - its cached
  store and the online entry Exchange automapped (section 4.4a) - and `list_folders` for the cached
  store's `storeId` answered with both: `LiveMailServiceTests.ListFolders_TestHub_FullTree_...` found two
  stores where it asserts one, which is also why there were 74 folders. `find_folder` for `Inbox` in
  that store offered two exact matches, so `FindFolder_FindsTheInboxByItsName_...` could not name one.
- **An Exchange folder ID no folder has was not refused.** A search scoped to the Inbox's ID answered,
  but one scoped to the root's ID with its six counter bytes set to `FF` - built by
  `LiveIds.UnknownFolderIdIn`, the helper master's own refusal test uses - answered too, where Q131-Q136
  say it must be refused as no folder's. Whether the second store entry is what answers it was not
  established.
- `LiveHealthTests.Health_...` (the automapped entry again) and
  `LiveMailServiceTests.Thread_IndexPath_AndComFallback` failed as in run 5.

None of this is mended on the branch: the first two are the folders-by-ID code's to settle, and depend
on what the maintainer decides about the automapped entry; this section records them.

**Decision 206 (a): Office's grace re-armed, and the write run again (2026-11-18).** The maintainer's
order: re-arm the grace once with Office's own tool, which also proves the cause; Microsoft 365 Apps
with the test account's licence only if that did not bring item creation back; a volume key from him
if neither did. Every step under a lease, the bystander's settings untouched:

1. Read over PowerShell Direct with the licence query of `Testbed/MEDIA.md`: `LicenseStatus` 5
   (notifications), `LicenseStatusReason` 0xC004F056, `GracePeriodRemaining` 0, SKU
   `Office24ProPlus2024VL_KMS_Client_AE`, `RemainingAppReArmCount` and `RemainingSkuReArmCount` 3.
2. 02:55 local: `C:\Program Files\Microsoft Office\Office16\OSPPREARM.EXE`, no argument, elevated: exit
   0, "Microsoft Office rearm successful." Read again: `LicenseStatus` 2 (out-of-box grace), reason
   0x4004F00C, 43,200 minutes - 30 days, to about 02:56 on 2026-12-18 - and **two re-arms left** of each
   count. Windows' own re-arm count is not touched by it.
3. Outlook quit gracefully and Windows restarted (`host/Restart-Guest.ps1 -Execute`, 43 s).
4. Run 7, one draft test: the runner started Outlook, with no activation wizard to close, and the draft
   landed in the test account's Drafts and was deleted - the cause proven, against the E_ABORT of runs 1
   and 2.
5. Run 8, the whole write selection, which the runner types again since this commit: 106 tests, 95
   passed, and none failed to make an item - no E_ABORT and no "The operation failed." anywhere in its
   output. The proofs: the test account held no tagged item and no test folder before; the two sweeps
   deleted 12 and 4 of the run's own items and left it at zero; the bystander was counted and not swept,
   one tagged item before and after (the Q138 leftover, below); the count tripwire censused the bystander
   item by item - 25 folders, 19 identified, 5 items - with 0 failures and 0 notes; Outlook did not
   crash.
6. Checkpoint `CP-09-OFFICE-REARMED`, taken with the VM saved after run 8: the newest, and the one the
   runner rests on.

Run 8's eleven failures, none of them Office's: five tests met the test account's mailbox twice - its
cached store and the entry automapped through the bystander's Full Access - and found two folders or
stores where they assert one (`ListFolders_TestHub_FullTree_...`, `FindFolder_FindsTheInboxByItsName_...`,
`MoveChain_TestFolderRoundTrip_...`, `GotoFolder_HubFolder_...`, `AFolderId_IsFoundMadeAndMovedInto_...`);
three found an Exchange folder ID no folder has answered instead of refused
(`AFolderIdNoFolderHas_IsRefused_...`, `ASearchScopedToAnExchangeFolderId_...`,
`FolderScopedSweep_AnUnknownFolderId_...`) - both run 6's findings, for the folder-ID stream;
`Health_OnThisMachine_...` read `degraded` for the automapped entry's missing index and
`Thread_IndexPath_AndComFallback` met `NoSubjectTimeMatch`, as in runs 5 and 6; and
`LiveDisconnectRecoveryTests.OutlookExit_...` closed the one Explorer window the run's Outlook had been
started with and then met an `ObjectDisposedException` in `TryCloseInvisibleExplorers` - not analysed
further here.

**Q138: the bystander's leftover, out of its Sent Items (2026-11-18).** The maintainer confirmed the one
tagged item the workstation years left in the bystander's Sent Items by its EntryID, and the tested
one-off `T2/LiveConfirmedLeftoverTests` (`-Filter 'Category=Live&Requires=ConfirmedLeftover'`) ran twice:

1. Run 9 (`f89c2ba`, from `CP-10-SDK11`, the .ost files downloaded afresh): **nothing removed**. The
   helper found one tagged row in Sent Items whose subject is the pinned one exactly, and whose id did not
   hash to the pin: a folder table's EntryID column on a cached Exchange store hands out a 24-byte
   short-term id, while the item answers with its 70-byte long-term one - the form the maintainer
   confirmed (a read-only check of that row: provider id equal, the rest not). The tripwire found no
   change. Since `9bed2b8` the pin is checked against the long-term id the opened item gives, and the
   removal recorded under the table's id, which is the one the census knows the item by.
2. Run 10 (`9bed2b8`, carried forward): the item matched, its parent was proven to be Sent Items, it was
   **moved to the bystander's Deleted Items**, and the copy the move handed back passed its check (the
   pinned subject, in Deleted Items, a new EntryID). Its `Delete()` returned without error but **did not
   purge it**: read back, Deleted Items still held one row with the pinned subject, so the removal was not
   recorded and the test failed; the count tripwire, which accepts only a recorded removal, failed the
   run on exactly that departure - Sent Items 2 to 1, the departed item TEST-TAGGED with the leftover's
   sent time, Deleted Items 4 to 5, every other folder of the bystander unchanged, at the post-run census
   and both re-censuses. A read-only check afterwards: Sent Items holds its one other item, and Deleted
   Items holds the leftover under a new 70-byte EntryID, received 2026-07-26 03:46, 7,312 bytes.

The item is now where an ordinary delete in Outlook puts it. Purging it from Deleted Items needs an
EntryID the maintainer has not confirmed - its new one - so it waits for his decision (TODO.md); why the
returned copy's `Delete()` did not purge is not established - a copy opened afresh by its new EntryID is
the obvious next try, in the test account first. (Both done on 2026-12-15, Q219 (a): below.)

**Decision 220 (a): Office's grace re-armed a second time (2026-12-15).** The maintainer's order of
that day: re-arm again before the grace runs out; make the runner read the licence and show the grace
left in every summary, and run only the tests that write nothing once it is gone; and when the free
re-arms are used up, a volume key (SPLA MAK) that he supplies - asked of him, and never obtained any
other way (220 (c)). Under a lease, local times (UTC+1):

1. 13:36, read over PowerShell Direct with the licence query of `Testbed/MEDIA.md`: `LicenseStatus` 2,
   reason 0x4004F00C, `GracePeriodRemaining` 3,680 minutes - 2.56 days, to about 02:56 on 2026-12-18 as
   recorded above - and two re-arms left of each count. Outlook had run since 11:58 on 2026-11-18, the VM
   saved in between, and both accounts read `ExchangeConnectionMode` 400 after the 27 days saved.
2. 13:36:52: `OSPPREARM.EXE`, no argument, elevated: exit 0, "Microsoft Office rearm successful." Read
   again: `LicenseStatus` 2, 43,200 minutes - 30 days, to about 13:37 on 2027-01-14 - and **one re-arm
   left** of each count.
3. 13:38:03: checkpoint `CP-11-OFFICE-REARMED-2`, taken running, a child of `CP-10-SDK11`: the newest until
   2026-12-30 (section 4.23). No restart: Office was in its grace throughout,
   and a run from the checkpoint restarts Windows and sets both .ost files aside anyway. **Never restore
   `CP-10-SDK11` or older again**, but for the first, which has no Office: its licence store holds the grace that
   ran out on 2026-12-18.

**When Office's licence runs out.** Office on this machine is never activated. It has days of its own, and once
they are over Outlook starts and reads but makes no item (`Testbed/MEDIA.md`, "The licence clocks"), so nothing
that writes can be tested. Three things give days:

| | What it gives | Where it stands |
| --- | --- | --- |
| Office, installed on a Windows that has never had it | 30 days from the first start of one of its programs, and three re-arms | used up about 2026-11-02 |
| A re-arm: `OSPPREARM.EXE`, which comes with Office | 30 days from the moment it runs; days still left are lost | two used, on 2026-11-18 and 2026-12-15, to about 13:37 on 2027-01-14. **One left** |
| A volume key | no end in days | the maintainer supplies it, and nobody else (decision 220 (c)) |

Microsoft's own numbers differ: 25 days before Office begins to ask, a re-arm that "resets the grace timer to 30 days", and
five re-arms where no KMS host was ever met
([re-arm](https://learn.microsoft.com/en-us/office/volume-license-activation/rearm-an-office-installation-on-an-image-when-using-kms-to-activate),
read 2026-12-31). What this Office reports is what counts, and the runner's `licence` line shows it on every run.

1. **The last re-arm**, between 2027-01-10 and 2027-01-13 (TODO.md): the steps of 2026-12-15 above, from the newest
   checkpoint, with Windows updated first in the same visit (section 4.23). Then the checkpoint `CP-13-OFFICE-REARMED-3`,
   and the runner's resting checkpoint moved to it. It lasts until about 2027-02-13.
2. **After that, build the machine anew**, by `Testbed/README.md` section 1d. Windows keeps the days and the count in its
   licence store on the disk (`SoftwareLicensingProduct`), and nothing of Office is in it until an Office program first
   starts; then it holds 30 days and three re-arms, together about four months (measured 2026-12-31 on `OutlookAI-Fresh`:
   no row before the first start, 43,199 of 43,200 minutes and three re-arms a minute after it). So restore the checkpoint
   of step E2, Office installed and never started, go on at E3, and give the checkpoints names of their own. Nothing is
   lost by it, because both mailboxes are at Microsoft, and it needs what every sign-in there needs: both credential files,
   and no key.
3. **Or the volume key**, once the maintainer has given it.

**The runner reads the licence (decision 220 (a), built 2026-12-15).** `host/Invoke-LiveTierOnGuest.ps1`
reads Office's licence on this VM in PREPARE, after the sign-in preflight and before the suite, with the
query of `Testbed/MEDIA.md`, asked again for a minute while it returns no row. The summary's `licence` line
gives the days of grace left, the day the grace ends (UTC) and the re-arms left, and summary.json's
`officeLicence` the same. Past the grace - `LicenseStatus` 0 or 5, or a grace at 0 minutes - the run keeps
to the tests that write nothing: its filter gets `&Writes=Nothing`, bracketed first when it holds an OR;
the verdict no longer asks for the sweep a whole run must prove; and the summary's first line says
NARROWED BY OFFICE'S LICENCE. A licence it could not read - no row - leaves the filter as it is, and the
line says NOT READ. Runs 11 to 13 below read it live, in the grace: `licence    in Office's grace: 29.9
day(s) left, to about 2027-01-14 12:37 UTC; 1 re-arm(s) left (LicenseStatus 2, reason 0x4004F00C)`. The
narrowing past the grace has run only in the runner's `-SelfTest`, on the build VM: the grace has not run
out since it was built.

**The live runs of 2026-12-15** (`host/Invoke-LiveTierOnGuest.ps1 -VMName OutlookAI-Exchange`; results in
`.work\guest-live-runs\<run>\` of the branch's worktree), all under one lease, which a host-side watcher held
between the runs and handed to each:

| Run | Revision | From | Total | Passed | Failed | Suite | Outlook |
| --- | --- | --- | --- | --- | --- | --- | --- |
| 11 | `0595eb5`, the write filter narrowed to `LiveDeletedItemsPurgeTests` (Q219 (a), the trial) | `CP-11-OFFICE-REARMED-2`, both .ost files set aside, the search index rebuilt | 1 | 1 | 0 | 35 s | started by the run; no activation wizard |
| 12 | `55560c0`, `Requires=ConfirmedLeftover` (Q219 (a), the purge) | carried forward | 1 | 1 | 0 | 19 s | already running |
| 13 | `fe38f76`, the write filter narrowed to `LiveExchangeHubArtifactTests`, which writes nothing (the closing run) | carried forward, after the Q216 measurement of section 4.9 | 1 | 1 | 0 | 13 s | started by the run; no activation wizard |

Run 13 closed the session: both accounts SIGNED-IN at `ExchangeConnectionMode` 700, the test account with no
tagged item and no test folder, and the bystander with no tagged item - the first run since 2026-10-03 to find it so. Each of
the three runs was narrowed, so none of them swept by its marker and the ledger holds them as not clean; the
next whole run sweeps them as earlier runs, and run 13's check found nothing of theirs to take. The VM was
saved and the lease released at 15:14.

**Q219 (a): the leftover out of the bystander's Deleted Items (2026-12-15).** The maintainer's answer to
Q219, (a): an agent reads the message's new ID, tries the purge on a test item in the test account first,
then purges this one. In order:

1. Read, READ-ONLY, at 13:37, before the re-arm's checkpoint and from the offline copy - both accounts in
   `ExchangeConnectionMode` 400 after the 27 days saved: Sent Items one untagged item; Deleted Items five
   items, one of them tagged - the pinned subject, a 70-byte long-term EntryID, received 2026-07-26 03:46,
   7,240 bytes (run 10's read-back gave 7,312). That EntryID's SHA-256, `fea3c0de1d2e...`, is the new pin in
   `T2/ConfirmedLeftover.cs`; the id itself stays on the guest.
2. The purge was rebuilt as one path, `LiveOutlookTestMailer.PurgeFromDeletedItems`: the item opened afresh
   from Deleted Items' own table - never the copy a move hands back - proven by its long-term EntryID AND its
   exact subject and by its parent, deleted, and read back: no row left with its subject, and the folder one
   item lighter (`DeletedItemsPurge.ReadsGone`). `T2/LiveConfirmedLeftoverTests` runs it on the bystander,
   behind the leftover's own gate; `T2/LiveDeletedItemsPurgeTests` on the test account, behind the write
   guard, and stays in the write run.
3. Run 11, the trial, in the test account, two drafts of the run. The first was moved to Deleted Items and
   `Delete()` called on the copy the move handed back, run 10's sequence: **Deleted Items still held its row,
   under the moved copy's own id** - run 10's failure, reproduced. The second was moved there too and purged
   by the new path: read back gone, no row with its subject, Deleted Items 2 -> 1. The test's cleanup, the
   sweep's own path, which takes items from the folder's Items collection, then deleted the first: 1
   deletion, nothing of the test left. The count tripwire: 0 failures, 0 notes.
4. Read again, READ-ONLY, after run 11's fresh download, both accounts at 700: Deleted Items seven items, one
   tagged, its id still hashing to the pin, received and size as in step 1.
5. Run 12, on the bystander: **purged from Deleted Items; read back gone, no row with its subject, no other
   tagged row, Deleted Items 7 -> 6**, and the bystander's tagged items in the folders the sweep covers 1 ->
   0. The count tripwire: 0 failures and one note, `churn: ... 'Deleted Items (self-pruning)' 7 -> 6 (-1)`;
   every other folder of the bystander unchanged. Exchange keeps the item in the mailbox's hidden
   Recoverable Items folder for its retention period; nothing of the live tier is left in the bystander.

So on this cached Exchange store, `Delete()` on the object `Move` hands back leaves the item where the move
put it, under the same id, and the item opened afresh from the folder goes at once. Why Outlook does that is
not established.

**Disconnected, and no sign-in had lapsed: the VM had no network (2026-12-28).** In the night both accounts read
`ExchangeConnectionMode` 400, twelve days after the VM's last run, and nothing on its screen asked for a
sign-in. Taken in this order at 10:50:

1. The guest held the address of 2026-12-16, its lease run out on 2026-12-17, and its gateway did not answer.
   Hyper-V's Default Switch had another range of addresses since the host's restart of 2026-12-26. Neither
   Microsoft 365 name resolved.
2. `ipconfig /renew`, and `/release` with `/renew` after it: no answer from the DHCP server, event 1001 with
   0x79, 122 s.
3. `Restart-NetAdapter -Name Ethernet` on the guest, over PowerShell Direct, which does not use its network: an
   address in the new range after 6 s, and both names resolved.
4. `host/Invoke-ExchangeSignIn.ps1 -Mode Preflight`, 11:02: both accounts `SIGNED-IN` at mode 700, nothing typed.

**So the network is the first thing to look at**, and since that day the script does it itself, in every mode and
so before every live run: it asks the guest whether it reaches `login.microsoftonline.com` and
`outlook.office365.com`, restarts the adapter once when it does not, and ends with `NO NETWORK` when that does
not help. After a restart of the adapter the preflight waits five minutes for an account to connect, not one.

**The live runs of 2026-12-28**, for the release (both `bd6c496`, carried forward, the VM saved after each):

| Run | Filter | Total | Passed | Failed | Suite |
| --- | --- | --- | --- | --- | --- |
| `20261228-111358-exchange-ec21c45a321a` | the whole write filter | 161 | 160 | 1 | 37 min 2 s |
| `20261228-123420-exchange-ec21c45a321a` | narrowed to `LiveMoveArchiveTests` | 2 | 2 | 0 | 1 min 46 s |

Of the 160, 104 did their work, 54 wrote NOT RUN - 52 measurements that run only when a run selects them alone,
the crash hunt, and `LiveDraftsLeaveAsNormalMailTests`, which needs a server that keeps a mail as it left - and 2
proved nothing for want of a case. The one red, `LiveMoveArchiveTests.MoveChain_...`, never got to its moves: the
mail it sends itself first was not in the Inbox after 180 s. Alone it passed. Where that mail was is not known,
because the clean-up took it away before anything looked; the waits that run printed were 12.7 s and 14.2 s. The
wait now says after 180 s in which folder the mail is, asks Outlook to deliver again, and goes on to ten minutes
where mail really leaves the machine (`T2/LiveInboxArrival.cs`).

**The call that ends Outlook: never ask Outlook's own store object for all its properties (2026-12-28).** From
another process, `IMAPIProp::GetProps` with no list of properties, on the MAPI store that `Store.MAPIOBJECT` hands
over, ended `OUTLOOK.EXE` (16.0.17932) both times it was made, once for each cached mailbox: 0xC0000005, a read
through a null pointer inside `OUTLOOK.EXE`, called from `OLMAPI32.DLL`; the caller got 0x800706BE after 19 and
12 s (`20261228-131127-exchange-2dc7002b7a5c`, a measurement on no branch). No mail was lost. The same question
to a store that the process opened in a MAPI session of its own, on the server, was answered in about 0.1 s.
Nothing in OutlookAI, its tools or its testbed uses `MAPIOBJECT`.

### 4.5 The frozen guest clocks - both Outlook guests, 2026-10-03 (Q130 (a) and (b))

**Why this section exists.** The maintainer's answer of 2026-10-03 to Q130
(`Docs/overnight-review-2026-10-03.md`): (a) freeze the clocks of `OutlookAI-Indexed` and
`OutlookAI-Unindexed` - time synchronisation off, every run from a checkpoint whose clock stands just after
the guest's data was built, so the data never ages; (b) anchor the one corpus-dependent timing test's window
to the data; and first, a 20-minute measurement of the one step that could stop (a): installing the add-in
on a frozen guest. Not the build VM (its runner needs the host's clock within 2 s) and not `OutlookAI-Exchange`
(Microsoft 365 sign-in needs real time). Raw logs: `.work\frozen-clock\` of the agent worktree `a5fd1dc3`.

**1. The measurement: the two-phase add-in install on a frozen guest - it does not block (a).** On
`OutlookAI-Unindexed`, from `CP-08-MAIL-SINK` - the checkpoint before `CP-09-ADDIN-READY`, which section 2.3's
unfrozen run of the same day started from - with the payload built on the host from `3b895d1` by
`Testbed/host/Publish-AddInPayload.ps1` (guard 3 `UNCHANGED` over 305 host lines; its throwaway signing
certificate `8C328F09...` valid from 2026-10-03T18:13:17Z). Every phase through `Register-InteractiveTask.ps1`,
as section 2.3 runs them:

| Step | What ran | Result |
| --- | --- | --- |
| restore | `CP-08` restored onto the saved VM, time sync turned OFF while it was saved, started | `Disable-VMIntegrationService` accepts a saved VM. The guest resumed at 2026-09-24T15:19:34.3Z - 1.8 s before `CP-08` was taken, 790,668 s (9.15 days) behind the host - and held that offset to 0.1 s over 20 s, and to the second through every step below |
| signatures | `Get-AuthenticodeSignature` in the guest | `vstor_redist.exe` `Valid` (its signer 2023-11-16 to 2024-11-14, timestamped); the product's installer `NotSigned` - a testbed build stops at the unsigned installer by design (`Publish-AddInPayload.ps1`, THE RELEASE BUILD) |
| Install | `-Phase Install -Execute`, default task (elevated) | **`INSTALLED-NEVER-RAN`, exit 2** - the VSTO runtime installed (`v4R` 10.0.60917), the trust entry and the install record written: as unfrozen (section 2.3 row 3) |
| manifest | the installed `OutlookAI.vsto`'s certificate against the guest's clock | `CN=OutlookAI Testbed`, notBefore 2026-10-03T18:13:17Z - **NOT YET VALID on the guest's clock, by 9.1 days** |
| FirstRun | `-Phase FirstRun -Execute`, `-RunLevel Limited` | **`BROKEN`, exit 1**, 250 s: COM start 3.4 s, `Connect = True`, the add-in answered `GetRestartNeeded()`, OUTLOOK.EXE NOT elevated, its registration reconcile wrote `Mcp\LastReconcileUtc` 3.6 s in, the tuning walk 4 of 13 - the product defect section 2.3 recorded that day, exactly as unfrozen (rows 6 and 8); this payload was `3b895d1`'s, from before Q128 fixed it (section 2.3, "The defect, fixed"). No window appeared during the run (the script's own check), no VSTO or Office event in the Application log, no VSTO alert log (`VSTO_LOGALERTS` is 1) |
| control | the five Cached Mode policy values from session 0, elevated, as row 9 there | - |
| FirstRun | again, Limited | **`ADDIN-READY`, exit 0**, 8 s: `LastReconcileUtc` 2.2 s in (written as the frozen clock's 2026-09-24T15:26:12Z), 13 of 13, token NOT elevated: as unfrozen (row 10) |
| `-Verify` | session 0 | `ADDIN-READY`, exit 0 - "the add-in has run since" |

So the VSTO runtime trusted and loaded an add-in whose manifests are signed by a certificate that is not valid
on the guest's clock for another nine days - the trust the installer writes is the inclusion list, keyed on the
public key - and raised no trust prompt; both phases reached the verdicts they reach unfrozen. **The future
risk the question named - a certificate renewed later, with a notBefore after the frozen date - is this case**:
every testbed build signs with a throwaway certificate made at build time, so every add-in installed on a frozen
guest from now on is "newer than its clock", and nothing in its trust path read the dates. It does not block (a).
**Not measured:** an Authenticode-signed installer whose certificate starts after the frozen date - a release
installer signed after a renewal of the maintainer's certificate, or a future SDK or VSTO redistributable. The
testbed installs none of those on a frozen guest today; `vstor_redist.exe` is timestamped, and section 4.1f found
two months of clock lag harmless to the SDK's signatures.

**2. A restart of a frozen guest, measured on the same guest.** `Testbed/host/Restart-Guest.ps1` without
`-Refreeze` refused, exit 2, dry run and `-Execute` alike, nothing changed. With `-Refreeze` it restarted the
guest in 27 s and **the guest came back 610,668 s (7.07 days) ahead of its own time** - at the host's time less
about 50 hours, whatever offset its clock last held - even with its present written to its clock (`Set-Date`)
just before the restart, so that write was taken out again; the correction after the boot left it -0.2 s off.
The shipped version, once more: the same 610,668.6 s, corrected to -0.0 s, and the guest's offset from the host
afterwards what it had been before both restarts. So a restart after a restore does not come back to the frozen
instant - measured now, where section 4.1f inferred it - and the only way to keep a frozen guest's time across one
is to set it after the boot, which is what `-Refreeze` does, for work outside a run only. On 2026-12-31 that
correction came out exactly an hour short, because the boot was in winter time and the guest's own date in summer
time; it now counts in UTC.

**3. The frozen checkpoints**, both made by `Testbed/host/Set-GuestClockFrozen.ps1 -FromCheckpoint
<base> -NewCheckpoint <name> -Execute`: the VM saved, the base restored onto it (Saved), time sync turned off
while saved, started - it resumes at the base's own instant - its offset from the host held to 0.1 s over 20 s,
OUTLOOK.EXE not running, the checkpoint taken between two clock readings, a proving restore, and the VM left
saved on it. `Testbed/testbed.json`, `frozenClocks`, records both:

| Guest | Frozen checkpoint | Made from | Frozen instant | The data at that instant (read off the frozen guest) |
| --- | --- | --- | --- | --- |
| `OutlookAI-Unindexed` | `CP-14B-FROZEN-CLOCK` | `CP-13B-LIVE-GREEN` (14:49:51Z, after green run 18) | **2026-10-03T14:50:12Z** (1791039012); the proving restore came back 0.3 s before it | the hub at anchor 14:37:29Z (`39EAB0AC...`, 56 items) - its newest item 13.7 min old; the bystander 01:17:22Z (`C0A5B75C...`), the identity store 01:18:26Z (`A14EAE6E...`); no corpus declared |
| `OutlookAI-Indexed` | `CP-20C-FROZEN-CLOCK` | `CP-18C-ALL-KINDS` (17:42:43Z) | **2026-10-03T17:43:06Z** (1791049386); the proving restore came back 2.2 s before it | the hub all-kinds at anchor 17:26:22Z (`D08B4C19...`) - its newest dated item 17.7 min old; the bystander all-kinds 06:38:42Z (`259A0F27...`), the identity store 06:39:44Z (`EB2F0B06...`), Corpus A `AB395B81...`, its newest item 2026-10-02T23:59:16Z |

**Why these instants hold for every run.** A run's suite must start within 45 minutes of the frozen instant -
`Set-GuestClockFrozen.ps1 -Verify` refuses later - and `T1/FrozenGuestClockTests` proves, from the records and
with the tier's own code, that every date check holds to 90 minutes after it, which leaves the suite 45 minutes
(guest one's full suite took 16 minutes in the runner's unfrozen run of the same hour): the guest's UTC offset is
+2 h at both ends - no run can reach 2026-10-25 - so the frontier margin is 115 minutes, and the hub's newest item
is 107.7 (guest one) and 103.7 (guest two) minutes old at the end; Corpus A's 30- and 60-day windows are fresh at
both ends, where a real clock would have refused the tier from 2026-11-02; and the unindexed guest's hub has the
same items inside its seven-day reach at its anchor and at the end. **Why each base's own instant** (decided on the
maintainer's behalf): it moves nothing the guest wrote. A clock set back nearer the hub's anchor would put the
base's own writes - the live run's index entries, the PSTs' times, the logs - in the guest's future, which
nothing measured; and a fresh hub rebuild before freezing would have given guest one a hub its resting checkpoint
never had. The cost is the 14 to 18 minutes already on each hub, which the 90-minute proof includes.

**4. What keeps a run on the frozen instant.**

* **The order of a run** - `Testbed/README.md` section 4c: lease, restore the frozen checkpoint, stage,
  `Testbed/host/Set-GuestClockFrozen.ps1 -VMName <guest> -Verify` (exit 0 `FROZEN` or no suite), Outlook started
  NOT elevated on the tier profile (`Testbed/guest/Start-OutlookUnelevated.ps1`), the suite, rest. No restart and
  no hub rebuild after the restore: the restore puts the hub back as it was built and wipes every artifact, which
  is why the per-run rebuild (section 3b) goes. The Outlook start is the other thing step 9a used to hand the
  suite, besides its rebuild; section 5 says why it is there.
* **The guard**, `-Verify`, read-only: time sync off, the guest restored from the recorded checkpoint, and its
  clock no more than 2 minutes before the frozen instant and no more than 45 minutes after it. A restart or cold
  boot after the restore, time sync turned back on, or a hand-set clock each fail it, naming the cause.
* **`Restart-Guest.ps1` refuses a frozen guest** (time sync off), exit 2, before anything changes; `-Refreeze` is
  for work outside a run. It is the only script here that restarts a guest - audited: the installers pass
  `/norestart` (the product's installer `/NORESTART`, `vstor_redist.exe` `/norestart`, the SDK's `/norestart`,
  whose 3010 leaves the reboot to the operator), `Set-OutlookIndexingDisabled.ps1` restarts the `WSearch` service,
  not the guest, and every guest script that needs Outlook closed or a reboot says to use `Restart-Guest.ps1`. The
  idle-saver only saves, and a saved guest's clock stops (section 4.1f); a host restart saves every testbed VM. So
  what is left - a cold boot by hand, or time sync re-enabled - is what the guard catches.
* **The freshness and frontier checks stay as guards**, unchanged in what they check: on a frozen guest a hub that
  reads stale or future, or an emptied corpus window, now means the clock moved, and their refusals say so and name
  the restore and the guard (`T1/FrozenGuestClockTests`).
* **Making a new frozen checkpoint** - after changing a frozen guest: restore its frozen checkpoint, do the work
  (`Restart-Guest.ps1 -Refreeze` if it needs a restart), rebuild the hub if it should be fresh (step 9a), close
  Outlook with a restart, take an ordinary running checkpoint, `Set-GuestClockFrozen.ps1 -FromCheckpoint` it,
  record it in `frozenClocks` - the T1 pins then prove its instant - and make it the resting checkpoint. A clone is
  then made again from it (`New-TestbedClone.ps1`), and the old one goes when no branch in use names it (section
  2.11). **The next one takes two things along:**
  1. **The leftover data file `throwaway@vm.invalid` comes out of the tier profile** (question 239; section 4.5b has
     what it is). It holds nothing and no run has failed on it, so it is no reason for a refreeze of its own.
     - Before the refreeze, make a small guest script of the detach step of
       `git show 5027bc1^:Testbed/guest/Reset-ThrowawayStore.ps1`: its `Test-ThrowawayFile` and `Select-ThrowawayStore`
       with their self-test cases, and the block that binds Outlook, refuses any profile but the tier's and calls
       `RemoveStore`. Leave out the settings it reads and the new file it attaches: the name is `throwaway@vm.invalid`
       and the folder `C:\OutlookAI-Tier\Throwaway`. Its `-SelfTest` passes on the build VM first.
     - After the restore, start Outlook on the tier profile (`Start-OutlookUnelevated.ps1`), run the script with
       `-Execute` through `Register-InteractiveTask.ps1 -RunLevel Limited`, and close Outlook with
       `Restart-Guest.ps1 -Refreeze`. That takes minutes, and `OutlookAI-Indexed`'s hub has 1.8 to spare (section
       4.12), so rebuild the hub there in the same go.
     - It is done when the profile of the new frozen checkpoint mounts the stores `Testbed/testbed.json` declares for
       that guest and no other: `outlook_health` lists no `throwaway@vm.invalid` any more.
  2. **The hourly clock check is switched off in the checkpoint itself** (question 240 (b)): run
     `Testbed/guest/Set-GuestClockHold.ps1` before the ordinary checkpoint is taken. Today the runner makes that call
     after every restore (section 4.5c).

  A guest built from nothing by `Testbed/README.md` section 1 has the second in its step 9a, and never had the
  leftover data file.
* **`Testbed/host/Invoke-LiveTierOnGuest.ps1`**, the guest runner (merged from the guest-one work at `8711f8d`,
  while this was being done): its default start and resting checkpoints are now the frozen ones, and its
  `-SelfTest` holds them to `frozenClocks`; a start checkpoint whose time sync is off - read off the checkpoint
  itself - makes its PREPARE step the clock guard and the Outlook start alone: no `Restart-Guest.ps1`, no hub
  rebuild, and `Set-GuestClockFrozen.ps1 -Verify` must say `FROZEN` or the run stops as not tested; it reads the
  guest's crash events from the guest's own clock (section 5 says why); `-RestOnGreen` from a
  frozen checkpoint is refused, because a green checkpoint stands a run later than the recorded instant; and
  `-Checkpoint` with an unfrozen checkpoint still runs the old way, restart and step 9a included. Had it run a
  frozen checkpoint unchanged, its PREPARE's restart would have been refused (exit 2) and the run stopped -
  loudly, not on a moved clock.

**5. The first runs from the frozen checkpoints** - this branch's suite, first (`2be8714` on guest two, `8d4d9e9`
on guest one) staged and run in README section 4c's order by a scratch driver that does what the runner's STAGE and
RUN do, with the guard between them; then, once the runner was merged, through `Invoke-LiveTierOnGuest.ps1` with the
section 4 changes (`26cfed8`, `8b7e1f5`, `d9b5d25`) - from the second on with `-RestingCheckpoint` naming the
guest's unfrozen resting checkpoint, which stays the resting one until this work is merged;
and X and Y, the scratch driver again, to compare the frozen and the real clock on one commit:

| Guest | Run | Guard before the suite | Suite | Safety |
| --- | --- | --- | --- | --- |
| `OutlookAI-Unindexed` | 1 | `FROZEN`, 110 s after the instant | 79: 54 passed, 25 failed - OUTLOOK.EXE crashed 3.5 min in (`OLMAPI32.DLL`, `0xc0000005`) and every later compose test met `RPC server is unavailable` | 0 tagged artifacts (2 late sent copies purged); tripwire 0 failures, 0 notes |
| `OutlookAI-Unindexed` | 2 | `FROZEN` | **79 of 79 passed**, no crash | 0 tagged artifacts; tripwire 0 failures, 0 notes |
| `OutlookAI-Indexed` | 1 (`8d4d9e9`, before master's guest-one fixes) | `FROZEN`, 2 min after the instant | 122: 101 passed, 21 failed - 13 `Store 'Corpus A' not found among 3 discovered index scopes` (and one `store scope not discoverable`), 7 `0x80041607` (`QUERY_E_TIMEDOUT`) on folder-scoped searches and `Search_TopOne` at exactly 100: the failures section 4.2e met on the real clock and master fixed at `8711f8d` (section 4.2f) - none a date check, and none `RPC server is unavailable`. The frontier test passed - `Hub population fresh ... its newest item is 26 min old ... under 115 min` - the corpus gate said `Freshness: OK`, and the date-range test asked for `the 30 days before corpus 'vm-indexed''s anchor`, 10 rows in 208 ms | 0 tagged artifacts; tripwire 0 failures, 0 notes |
| `OutlookAI-Unindexed` | runner A (`26cfed8`, master merged; Outlook not started before the suite) | `FROZEN`, 99 s after the instant | 81: 55 passed, 26 failed - Outlook lost from `UpdateDraft_AddsAndRemovesAttachments` on, every later compose test `RPC server is unavailable`; the runner counted 0 crashes because it searched the guest's log from the HOST's clock (fixed, below) | 0 tagged artifacts; tripwire 0 failures |
| `OutlookAI-Unindexed` | runner B (`8b7e1f5`, Outlook started NOT elevated before the suite) | `FROZEN` | 81: 55 passed, 26 failed - the same, from the same test | 0 tagged artifacts; tripwire 0 failures |
| `OutlookAI-Unindexed` | X (`8b7e1f5`, the scratch driver, Outlook started, the guest's events read before the rest) | `FROZEN` | **81 of 81**, no crash event | 0 tagged artifacts; tripwire 0 failures |
| `OutlookAI-Unindexed` | Y (`8b7e1f5`, the same state on the REAL clock: `CP-13B-LIVE-GREEN`, time sync on, no restart, no rebuild, Outlook started) | - | **81 of 81** | 0 tagged artifacts; tripwire 0 failures |
| `OutlookAI-Indexed` | runner (`8b7e1f5`) | `FROZEN`, 85 s after | 127: 114 passed, 13 failed - 12 compose tests on `RPC server is unavailable`, and `LiveFolderIdentityTests.FolderId_Survives...` (a moved folder not yet found under its new parent - COM folder calls, no clock in them) | 0 tagged artifacts; tripwire 0 failures; frontier `24 min old`, corpus `OK` |
| `OutlookAI-Indexed` | runner (`d9b5d25`), alone on the host | `FROZEN`, 77 s after | **127 of 127**, 0 crashes searched from the guest's clock | 0 tagged artifacts; tripwire 0 failures, 0 notes; frontier `24 min old ... under 115 min`, corpus `Freshness: OK`, the window from the data, 10 rows in 42 ms |
| `OutlookAI-Unindexed` | runner (`d9b5d25`), alone on the host | `FROZEN`, 77 s after | **81 of 81**, 0 crashes searched from the guest's clock; the two `PROVED NOTHING` lines this guest always prints | 0 tagged artifacts; tripwire 0 failures |

**The compose failures are intermittent, and nothing ties them to the clock.** The same commit failed through the
runner from the frozen checkpoint (B) and passed 81 of 81 from it 25 minutes later (X), and 81 of 81 on the real clock
from the same disk state (Y); on guest one one frozen run failed and the next was 127 of 127; and the runner's run of
master on guest one on the real clock with the hub rebuilt, the same hour (`20261003-202603-indexed-dc1b5c5d51cd`,
section 4.2f), failed the same way with an OUTLOOK.EXE crash. In every failing run Outlook went away mid-compose; in
run 1 the guest's log recorded the crash (`OLMAPI32.DLL`, `0xc0000005`). Neither host load nor the runner separates
the failing runs from the green ones. *Its rate, its cause and its fix are section 4.6 (2026-10-04).*

**Two things the first runner runs taught, both fixed here.** (1) On a frozen guest the runner's crash count was
blind: it searched the guest's Application log from the HOST's clock, hours ahead of every event the guest wrote -
`Get-CrashEventsSince` now reads the guest's own clock before the suite, and `-SelfTest` pins it. Any other script
that hands a host instant to a frozen guest has the same trap; none does today. (2) A frozen start must still hand
the suite the state step 9a used to: Outlook running NOT elevated on the tier profile, its window up - the frozen
checkpoint holds Outlook closed so that staging can swap the commit in, and the suite then started Outlook itself, by
COM and without a window. The runner now starts it with `Testbed/guest/Start-OutlookUnelevated.ps1` after the guard.
(It did not stop runner B's failure; it restores the established hand-over, which every green run before Q130 had.)

**MSBuild with files the host dated after the guest's clock** - the other unmeasured item of section 4.1f: every run
above staged the commit's source with the host's file times, hours after the frozen clock, and every one built it,
proved it `TEST-READY` and ran it. Whether `dotnet test` then rebuilds every run - its outputs can never be newer
than those inputs - was not read off a build log, and the suite times do not say (7 min 37 s to 8 min 56 s frozen,
7 min 55 s on the real clock).

**6. Q130 (b), the window.** `LiveIndexSearchTests.ProbeParity_DateRangeQuery_HitsUnder2s` now asks for the 30
days BEFORE the declared corpus's anchor - `[2026-09-03, 2026-10-03)` for Corpus A, which select the same 24,596
of its items on every run - and, only where no corpus is declared, the last 30 days of the clock
(`T2/LiveDataWindow.cs`; `T1/LiveDataWindowTests` pins both branches, the 24,596, and from the compiled IL that the
test computes no window of its own). On a frozen guest the two coincide; on a real clock the test now keeps timing
a date predicate over the big store after 2026-11-01.

**Observed 2026-11-18: twice a frozen guest's wall clock moved ahead in the middle of a run.**
`Testbed/guest/Register-InteractiveTask.ps1` waited for the suite on the guest's wall clock, and on
`OutlookAI-Unindexed` it reported "No exit.txt after 7200 s" 40 min 17 s after the host started the call (a Q149 run,
`20261117-165153-unindexed`) and "No exit.txt after 9000 s" 34 min 50 s in (another, `20261118-041455-unindexed`) -
each time with the suite still running. So the clock moved at least 1 h 20 min and 1 h 55 min ahead; the first run
then met "The credential is invalid", which is what the old checkpoint's password, expiring 24 days after its instant
(section 4.5a), does on a clock moved to the real date. Time sync read off before both and before the next run on
that guest, and neither branch sets the clock or the time zone. The cause is Windows' own hourly clock check, found on
2026-11-20 and switched off after every restore since 2026-12-15 (section 4.5c). The guest scripts' waits run on a
stopwatch since, so a moved clock no longer ends them early.

### 4.5a The guest account's password, set never to expire - every checkpoint a runner restores, 2026-11-17

**Why this section exists.** Windows' default maximum password age is 42 days, and nothing in the testbed
said otherwise for `vmadmin` - although `Testbed/README.md` section 4 always said its password must never
expire. On 2026-11-14 `OutlookAI-Exchange`'s expired and PowerShell Direct answered "The credential is
invalid" (stream A set the flag through that VM's console). The other three VMs were read the same day, each
from the checkpoint its runner restores, with time synchronisation off so that the guest stood at the
checkpoint's own instant and the old password still logged on:

| VM | Password last set | Expires | The checkpoint a runner restores, and its clock | Met it? |
| --- | --- | --- | --- | --- |
| `OutlookAI-Build` | 2026-10-03T01:46:16Z | 2026-11-14T01:46:16Z | `CP-03-SDK-TEST-READY-UTC`, 2026-10-03T22:10:40Z, then time sync to the real date | **every run from 2026-11-14** |
| `OutlookAI-Indexed` | 2026-09-15T13:47:55Z | 2026-10-27T13:47:55Z | `CP-20C-FROZEN-CLOCK`, frozen at 2026-10-03T17:43:06Z | no - 24 days after the frozen instant; only an unfrozen checkpoint, which syncs to the real date, meets it |
| `OutlookAI-Unindexed` | 2026-09-15T17:49:26Z | 2026-10-27T17:49:26Z | `CP-14B-FROZEN-CLOCK`, frozen at 2026-10-03T14:50:12Z | no - as above |

Maximum password age read 42 days on all three (`net accounts`). Raw logs: `.work\vm-pool\` of the worktree
`stream-f-vm-pool`.

**The build VM: its base made again under its own name**, so every worktree's runner uses it unchanged. Under
the runner's lock and a lease: the old `CP-03-SDK-TEST-READY-UTC` restored onto the saved VM, time sync
turned OFF while it was saved, resumed - the guest at 2026-10-03T22:10:40Z; `Set-LocalUser -Name vmadmin
-PasswordNeverExpires $true`, read back as never; saved, time sync ON while saved, resumed - the runner's own
path to the real date, the clock within 0.1 s in 4 s - and a fresh PowerShell Direct logon at
2026-11-17T15:20:01Z, after the old expiry, read never too. It did not settle in 15 minutes: Windows
Defender's Scheduled Scan, overdue after the 44-day clock jump, held its CPU at 2 to 5 % - the jump every run
of the old base made too - so the new checkpoint was taken during it. The old checkpoint was renamed
`CP-03-SDK-TEST-READY-UTC-PW-EXPIRES` and kept; the new `CP-03-SDK-TEST-READY-UTC`, its child, was taken
running at 16:35:09 local, with time sync on in it, restored and saved. Proved by the runner's full run of
master `050e734` (below). `CP-01-WIN-CLEAN` and `CP-02-SDK-TEST-READY` keep the old expiry: no runner restores
them, and a step that does - a rebuild from `CP-01`, or `CP-02` for a W. Europe base - sets the flag the same
way first.

**The two Outlook guests: new frozen checkpoints**, by section 4.5's "Making a new frozen checkpoint", each
under a lease: the frozen checkpoint restored (time sync off travels with it), the flag set and read back,
OUTLOOK.EXE not running, an ordinary running checkpoint taken of that, and `Set-GuestClockFrozen.ps1
-FromCheckpoint <it> -NewCheckpoint <new> -Execute`:

| Guest | Old frozen | Ordinary | New frozen | Frozen instant | Offset held over 20 s | Proving restore |
| --- | --- | --- | --- | --- | --- | --- |
| `OutlookAI-Indexed` | `CP-20C-FROZEN-CLOCK` | `CP-21C-PW-NEVER-EXPIRES` | `CP-22C-FROZEN-CLOCK` | 2026-10-03T17:43:33Z (1791049413), 27 s after the old one | 0.0 s | 1.2 s before the instant |
| `OutlookAI-Unindexed` | `CP-14B-FROZEN-CLOCK` | `CP-15B-PW-NEVER-EXPIRES` | `CP-16B-FROZEN-CLOCK` | 2026-10-03T14:50:40Z (1791039040), 28 s after the old one | 0.0 s | 0.3 s before the instant |

Nothing else changed - the hubs, bystanders, identity stores and Corpus A are the old checkpoints' - so each
`hubPopulation` record stands, and `T1/FrozenGuestClockTests` proves the date checks from the new instants as
from the old: half a minute closer to the 115-minute frontier margin, 108.2 and 104.2 minutes at the end of
the longest run. `testbed.json`'s `frozenClocks` and `Testbed/host/Invoke-LiveTierOnGuest.ps1` name the new
checkpoints. The old ones were kept for the branches whose runner still named them. `CP-20C-FROZEN-CLOCK` and
`CP-14B-FROZEN-CLOCK` are still on the guests; their password expires 24 days after their instant.

**A new guest sets the flag at its first logon**: `Testbed/guest/Complete-FirstLogon.ps1` has a step for it
and reads it back, and `Testbed/host/New-AnswerFile.ps1` refuses to build an answer volume whose first-logon
script does not set it, read from the script's syntax tree; its new `-SelfTest` pins both on the committed
template and script. Not yet proved by an install: that takes a fresh unattended install from a volume built
after this change.

### 4.5b The throwaway data file every frozen checkpoint carries - both Outlook guests and their clones, found 2026-11-20

**Why this section exists.** Since 2026-10-03 every frozen checkpoint of both Outlook guests, and every clone
made from one, holds a store in the tier profile that nothing declares: `throwaway@vm.invalid`, the data
file of Q96 (iv)'s created-folder proof. It was found on `OutlookAI-Unindexed3` on 2026-11-20, in
`outlook_health`'s list of the stores the local index holds nothing for, and traced the same day through the
run records (stream R2c). Taking it out means new frozen checkpoints, the maintainer's call under Q130:
question 239.

**Where it came from.** The guest script `Reset-ThrowawayStore.ps1` (step 9a-ii, Q96 (iv)) detached the last
run's throwaway data file and attached a fresh `C:\OutlookAI-Tier\Throwaway\throwaway-<stamp>.pst` to the tier
profile, renamed `throwaway@vm.invalid`, before each live run. `5027bc1` removed the script, with the proof it
served, on 2026-10-03 at 18:19 local, when Q85's "must report" was dropped (section 8 item 25); nothing has
detached a leftover since. Two checkpoints were taken while one was attached:

| Guest | The attach | The checkpoint taken over it | Its log |
| --- | --- | --- | --- |
| `OutlookAI-Unindexed` | run 18 of section 4.1e, 2026-10-03 16:40:54 local: `throwaway-20261003T144058Z.pst`, `detach : none` | `CP-13B-LIVE-GREEN`, 16:49 local, right after that run | `.work\g2-live-green\logs\20261003-164054-run18-reset-throwaway.log` of the agent worktree `a634a99d` |
| `OutlookAI-Indexed` | section 4.2e's P2, at `086a787`, a branch that did not have `5027bc1` yet, 19:31:20 local: `throwaway-20261003T173126Z.pst`, `detach : none` | `CP-18C-ALL-KINDS`, 19:42:43 local, after P2's live run and a restart | `.work\g1-d62\logs\20261003-193120-p2-reset-throwaway.log` of the agent worktree `a24876cb` |

Neither section's record of its checkpoint names the store. `CP-17C-CORPUS-160K` has none: both of that
afternoon's runs from it, `20261003-184107-indexed-e5bec941e298` and `20261003-195550-indexed-19e6021fb685`,
logged `detach : none` before attaching their own, and each restored `CP-17C` at its end.

**Carried since**, because the freezes (section 4.5), the password remake (4.5a) and the .NET 11 refreeze (4.12)
each took the profile as it stood: `CP-14B`, `CP-16B` and `CP-18B-FROZEN-CLOCK` on `OutlookAI-Unindexed`,
`CP-20C`, `CP-22C` and `CP-24C-FROZEN-CLOCK` on `OutlookAI-Indexed`, and the clones `OutlookAI-Unindexed2`
(`CP-16B`), `OutlookAI-Unindexed3` (`CP-18B`), `OutlookAI-Indexed2` (`CP-22C`) and `OutlookAI-Indexed3`
(`CP-24C`). `T2/LiveTableSortProbeTests` prints one `STORE` line for each store of the tier profile, and every
run with that test shows this one - `STORE throwaway@vm.invalid - NOT PROBED (InvalidOperationException): Store
'throwaway@vm.invalid' has no Inbox that can be opened without creating one` - from the first runs on `CP-18C`
(`20261003-202603-indexed-dc1b5c5d51cd`) and `CP-14B` (`20261003-222830-unindexed-1b5da1e70f7e`) to
2026-11-20 (`20261120-104630-indexed-2593d0bf07a8` on `OutlookAI-Indexed3`,
`20261120-111254-unindexed-2593d0bf07a8`).

**What it holds, and why no run has failed on it.** The file was made with Deleted Items alone - every reset's
verify line reads `top-level folders [Deleted Items]` and `Drafts designation NotFound` - and no account
delivers into it. Since `5027bc1` took out `throwawayStoreDisplayName` it is in no settings file, so neither
the count tripwire nor the sweep watches it, as D68 of `Docs/overnight-review-2026-10-03.md` ruled for the
throwaway from the start, and every run since has passed with it there. It shows in that probe's `NOT PROBED`
line and in `outlook_health`'s list of stores the local index holds nothing for (on `OutlookAI-Unindexed3`,
2026-11-20: the tier, identity, bystander and throwaway stores). `Testbed/testbed.json`'s "exactly three
stores" are reads from before either attach (2026-09-24 and 2026-10-03 08:33) and stand as written.

**The next refreeze detaches it**; section 4.5, "Making a new frozen checkpoint", has the steps. Until then it
stays (question 239, put to the maintainer on 2026-11-20): a refreeze made for this alone moves each frozen instant by about five minutes, as section 4.12's did, and
the indexed guest's hub has 1.8 minutes of its frontier margin to spare (section 4.12), so it would need a hub
rebuild as well.

### 4.5c The hourly clock check, turned off after every restore - both Outlook guests and their clones, measured 2026-11-20, in the runner since 2026-12-15 (240 (a))

**What jumped the frozen clocks.** Stream K2's seven hunting runs that lasted past about 35 minutes all met the
guest's clock leaving its frozen instant for the real date (section 4.15): about 36 minutes into the suite on
`CP-18B-FROZEN-CLOCK`, about 51 on `CP-24C-FROZEN-CLOCK`, each time at the same guest time. The System log calls it
"System time synchronized with the hardware clock", process 4. With no time service in control - time
synchronisation off, Windows' time service stopped - Windows keeps periodic time adjustment disabled, and in that
mode, Microsoft writes, "the system may adjust the time of day using its own internal time synchronization
mechanisms", which "can include noticeable jumps in time": it compares its clock with the hardware clock about
once an hour, from an hour after boot, and corrects any gap of more than a minute. A VM's hardware clock follows
the host's real time, and a restore does not take it back. Every frozen checkpoint was taken less than an hour
after its guest's boot - `CP-16B` 16.6 minutes after, `CP-18B` 21.8, `CP-24C` about 6 - and the saved state keeps
the countdown, so every restore meets the first check: 43.4, 38.3 and 53.8 minutes after the restore.

**Measured on `OutlookAI-Unindexed2`, from `CP-16B-FROZEN-CLOCK`, under a lease, restored and saved after each
run.** Without the fix the clock jumped 43.6 minutes after the restore, from 2026-10-03T15:34:05.42Z - the very
guest time K2's `CP-18B` runs jumped at, though `CP-16B` is five minutes older, so the moment is tied to the guest's
uptime (3,600.4 s), not to the checkpoint or the restore - to the host's time, then left summer time (a second
event, the zone's offset +2 to +1). With periodic time adjustment enabled at the normal rate three seconds after
the restore - one call, `SetSystemTimeAdjustment(increment, FALSE)` - the clock did not move in the 52 minutes
watched, 8.6 minutes past the check, and kept the host's pace to 0.1 s; Microsoft documents that in that mode "the
system will not interfere with the time adjustment scheme, and will not attempt to synchronize time of day on its
own". It is kernel memory: a restore puts the checkpoint's state back. The measurement's script and logs are in
`.work\q-clock\` of the main checkout.

**Since 2026-12-15 the live runner makes that call after every restore of a frozen checkpoint**, as soon as
`Testbed/guest/Set-GuestClockHold.ps1` - this checkout's copy, whatever commit is tested - is on the guest, before the
payload swap, the frozen-clock guard and the suite. It reads the state back, and when the check is not off the run
stops before the tests, not tested (exit 3), and the guest rests as after any run; `summary.json`'s `clockHold`
records the state. Question 240 (b), the same change baked into new frozen
checkpoints, waits for the next refreeze that is needed anyway (section 4.5, "Making a new frozen checkpoint").

### 4.6 Crash dumps, and the compose crash they caught - both Outlook guests, 2026-10-04

**Why this section exists.** OUTLOOK.EXE died now and then in the compose tests on both guests - `wwlib.dll`
once on guest one (4.2f, run 4), `OLMAPI32.DLL` on guest two (4.5 run 1; 4.1e's E3 and run 9 at `0x2E411`),
and other runs lost Outlook mid-compose ("RPC server is unavailable") - and the guests kept no dump, so
there was nothing to read. Raw material: `.work\crash-repro\` and `.work\guest-live-runs\` of the agent
worktree `a467ede5` - every run's `summary.txt` and the report beside each of its 32 dumps (`<dump>.txt`). Three dumps
are kept whole - the first from master's compose runs (`20261004-011320-indexed-...`), the first soak's
(`20261004-013517-unindexed-...`) and the `MailItem.Close` variant's (`20261004-041412-unindexed-...`); the other 29,
about 1 GB each, were deleted for disk space once read.

**1. The guests keep full dumps now.** `Testbed/guest/Set-OutlookCrashDumps.ps1` writes Windows Error
Reporting's `LocalDumps` key for `OUTLOOK.EXE` and `WINWORD.EXE` - `DumpType` 2 (full), `DumpCount` 10 -
into `C:\OutlookAI-Q5\crash-dumps`, Authenticated Users Modify, because Outlook runs NOT elevated and a
filtered token cannot write where only administrators may. Nothing is installed. `Invoke-LiveTierOnGuest.ps1`
runs it after every restore with its own checkout's copy - no checkpoint changed, so the frozen instants of
4.5 and their T1 pins stand - fetches every dump into `dumps\<guest>\` before the guest rests, counts an
Outlook dump as a crash even when its event was missed, and puts `host/Read-CrashDump.ps1`'s first look into
`summary.txt`. Proved on both guests (`-ProveCrashDumps`): a throwaway copy of `rundll32.exe`, crashed on
`DebugBreak` in session 1 NOT elevated, as Outlook runs, left a 30 MB full dump within seconds. Outlook's
own dumps are about 1 GB (989 MB the first); every one of the 30 taken here was fetched and read.
*Since 2026-12-26 a run keeps one dump a crash, the first, and the reading of every one
(`Select-SpareDump` in the runner says why). The dumps this runbook calls kept were deleted that night,
44 files and 40 GB, when the disk was nearly full; their readings, `<dump>.txt`, stay in each run.*

**2. Reading them with what ships with Windows.** `host/Read-CrashDump.ps1` parses the minidump itself and
unwinds the faulting thread with `dbghelp.dll`'s `StackWalk64`, fed the dump's memory and each module's
`.pdata`; a frame is named `module!export+0xN` when its function is exported, else module, offset and the
start of its function. Checked first on a dump of a running `PING.EXE` on the host: every thread unwound to
`RtlUserThreadStart`, the export names right. Office has no exports for most of itself and no RTTI, and
Microsoft's symbol server publishes no PDB for this build (404 for `outlook.pdb` and `olmapi32.pdb` by their
GUIDs, while Windows' `combase.pdb` answered) - so Office frames stay module and offset, and what follows was
read off the dump's memory: the faulting code's bytes, the objects it touched, and the stack arguments of the
COM call in progress. No debugger was needed (QUESTIONS.md, decision of 2026-10-04, item 2).

**3. What every dump says** - 30 of 30, both guests, the master build and every variant below:

* `access violation (0xC0000005)` READING address 0 at `OLMAPI32.DLL+0x2E411`, on Outlook's MAIN thread.
* The faulting function (`OLMAPI32+0x2E3F8`) resets a holder - `if (m0) { m8->Release(); m8 = 0; ...;
  m0 = 0; }` - whose `m0` was `0x40000` and whose `m8` was NULL: its own invariant broken. The holder sits at
  `+0xA0` of an OLMAPI32 object whose `Release` (stack frame 3) is destroying it, beside the string
  `\REGISTRY\USER\<SID>\Software\Policies\Microsoft\Office\`; another object of the class, with the same
  string, lay destroyed cleanly in the heap.
* The destruction is reached from an INCOMING COM call: the message loop, `combase!CStdStubBuffer_Invoke`,
  `rpcrt4!NdrStubCall2`, oleaut32, then `OUTLOOK.EXE+0x207C60` - which sits in slot 6, `IDispatch::Invoke`,
  of dozens of Outlook's vtables - then a shared `Release` and some 25 Outlook frames into OLMAPI32.
* The call: that `Invoke` frame's stack arguments read `wFlags` 3 (a method) and one argument, `VT_I4` 0.
  In `new_draft` that is one call - `Inspector.Close(0)`, olSave, on the hidden compose inspector of the
  item `Items.Add` had just returned - and the tests' own error, "a draft may have been saved", is raised only
  past that point. A variant that closed with `Close(1)` crashed with `VT_I4` 1 (item 5).

So the COM objects involved: the hidden compose inspector of a just-created mail item, its close, and an
Office-policy watcher in OLMAPI32 that the teardown destroys half-built. The fault is inside Outlook.

**4. Reproducing it.** The compose classes alone - the 36 tests of `LiveUpdateDiscardTests`,
`LiveHtmlDraftTests`, `LiveDraftOptionsTests`, `LiveDraftTests`, `LiveHeadlessComposeParityTests`,
`LiveSignatureTests`, `Phase4LiveMcpToolShapeTests` and `LiveHeadlessGuaranteeTests`, the runner's
`-FilterSuffix '&(FullyQualifiedName~...|...)'` - on master `01d3eff`: guest one crashed in 2 runs of 10,
guest two in none of 4; guest two's full tier in none of 3. A scratch soak test, never merged (QUESTIONS.md,
item 5): a `LivePhase4Fixture` class whose one test runs `new_draft` with a signature override 400 times on the
hub, revises every second draft with `update_draft` and deletes each through `LiveOutlookTestMailer`, run with
`-FilterSuffix '&FullyQualifiedName~LiveComposeSoakTests'` from a commit built outside the branch. It crashed
after 64 iterations on guest one and after 37, 17 and 49 on guest two: 4 crashes in 171 new drafts, about one in 40.

**5. What it is not** - each a scratch variant of the compose, run in the same soak:

| Variant | Iterations to the crash, each run |
| --- | --- |
| the build as it was | 64; 37, 17, 49 |
| the Word document released before the close | 26, 164 |
| a 250 ms pumped wait before the close | 52, 244 |
| a 2 s pumped wait before it | 237 |
| OutlookAI's add-in disconnected first (`COMAddIns('OutlookAI').Connect = False`, read back False) | 70, 4 |
| `CurrentItem.Save` and `Close(olDiscard)` instead of `Close(olSave)` | 13, 25, 7 - in `Close(1)` |
| the editor promoted first (park, `Activate`, pumped settle), as update_draft does | 59, 40 |
| the item saved before its inspector was opened | 18, 39 |
| no signature override | 73, 16 |
| no signature override and no picture embedding | 49, 126 |
| no `SendUsingAccount` | 121, 56 |
| the `Items` collection released right after `Add` | 46, 36 |
| the inspector used only for Outlook's own signature injection, closed with no Word work in it | 24, 28 |
| the same, ended by `MailItem.Close(olDiscard)` instead of the inspector's close | 308, and the second run - in `MailItem.Close(1)` |
| `update_draft` alone, 400 revisions of one draft (an item opened by EntryID) | none in 400 |
| saved, released, re-opened by EntryID, and revised the update_draft way | none in 4 runs of 400 |

A plain re-open followed by the old compose also never crashed (2 runs of 400), but it committed nothing - 400
bodies of 400 missing - because a saved draft's hidden inspector edits nothing without the update_draft path,
as `ReviseHeldDocument`'s notes say. So: closing an inspector that was ever opened on the object a creator
returned - whatever was done in it - crashes Outlook about once in 40; an inspector on an item opened by
EntryID never did. Why the policy watcher is half-built is Outlook's to answer; OutlookAI's part is never to
hand it that close.

**6. The fix** (`0301332`, `ccab5c9`). `new_draft`, `reply_draft`, `replyall_draft` and `forward_draft` never
open an inspector on the object `Items.Add`, `Reply`, `ReplyAll` or `Forward` returned. `ComposeReopened`
saves it as it stands, re-opens it by EntryID, releases the original, and composes through
`ReviseHeldDocument` - the update_draft path: one held inspector, the editor promoted, the signature and body
placed in Word, `CurrentItem.Save`, `Close(olDiscard)`; the HTML splice stays the fallback. The old in-place
compose and `CloseHiddenInspector` are gone. One behaviour had to move with it: Outlook injects an account's
default signature only into an inspector on the creator's object, so `ComposeReopened` inserts the account's
configured default itself - the profile's "New Signature" or "Reply-Forward Signature", in Outlook's default
profile, as `list_signatures` reads them - only when the agent named no signature and Outlook injected none
(QUESTIONS.md, item 4). `T1/ComposeOnReopenedDraftTests` pins it from the sources: no creator does inspector
work, `ComposeReopened` releases the creator's object before the revision and hands the revision the re-opened
item, and inspectors are opened only in `ReviseHeldDocument` and `TryApplySignatureOverrideToDraft`, on items
opened by EntryID.
*The trade-off:* a re-opened draft's hidden inspector edits nothing until it is activated, so new drafts now take
update_draft's editor promotion - the window parked off-screen, `Activate`, anything shown hidden again - on a
windowed Outlook too, where D49's compose left a windowed Outlook's windows alone. Nothing reaches the screen
(`LiveHeadlessComposeParityTests` and `LiveHeadlessGuaranteeTests` pass), and update_draft has always done this.

**7. After** - `ccab5c9` (`0301332` where named), the same guests, the same frozen starts:

| What | Before (`01d3eff`) | After |
| --- | --- | --- |
| The soak, 400 new drafts a run | 4 crashes in 171 drafts (4 runs) | none in 2,400 - 4 runs of 400 on `ccab5c9`, 2 on `0301332`; 0 bodies missing |
| The compose classes (36 tests) | guest one 2 crashes in 10 runs, guest two 0 in 4 | 36 of 36 in 10 runs of 10 on each guest, no crash |
| The full tier | guest two 81 of 81 in 3 runs of 3 | guest one 127 of 127 in 2 runs of 2, guest two 81 of 81 in 2 runs of 2, no crash |

Had the rate stayed at 4 in 171, 2,400 clean drafts would have had a probability of about 10^-25; at the lowest
rate any crashing variant showed (one in 309), about 0.04 %. The suite-level comparison alone would not prove it
(two crashes in 14 runs against none in 20); the soak does. The business-account signature test
(`NewDraft_BusinessAccounts_BodyAboveTheirOwnIntactHtmlSignature`) failed on `0301332` - the re-opened draft gets
no signature from Outlook - and passes on `ccab5c9`, which inserts it (item 6).

**8. What stays open.** The `wwlib.dll` crash of 4.2f run 4 was never caught in a dump. It struck in
`NewDraft_Hub_SignatureOverride`, inside the compose this replaced, so it is most likely the same close
reaching Word's teardown first - inferred, not observed; every dump here was `OLMAPI32+0x2E411`, and the
guests now keep the next one, which every live run fetches and reads by itself. The default-signature insertion reads the default
profile's settings: a signature Outlook would pick by other means - roaming signatures in an Exchange Online
mailbox, a Group Policy MailSettings value - or an Outlook running on another profile was not measured, and
no guest has one.

---
### 4.7 The pools: clones of the build VM and the two Outlook guests, 2026-11-17

**Why this section exists.** Eight agents worked in parallel that day, and every one queued on
`OutlookAI-Build` and the two Outlook guests: at 16:58 one build run held the VM and six waited, and a
run started at 16:43 waited 22 minutes for it. The maintainer: *"try to parallelize as much as
possible. Even create extra virtual machines if you think that can speed things up."* So each VM a
runner restores got CLONES - whole copies of it at that checkpoint - and the runners take whichever
copy is free. `Testbed/host/TestbedPool.ps1` lists the pools, `Testbed/host/New-TestbedClone.ps1` makes
the clones, `testbed.json`'s `vmPools` records them, and `Testbed/README.md` sections 1c, 4a and 4c say
how to use them. Raw logs: `.work\vm-pool\` of the worktree `stream-f-vm-pool`.

**Checked before the first clone:**

| Check | Finding |
| --- | --- |
| Licensing and activation | Windows on every testbed VM is the consumer Pro image (`MEDIA.md`), unactivated: no expiry, a watermark and nags. Office on the Outlook guests is ProPlus 2024 volume, a KMS client that has never reached a KMS host: installed 2026-09-15, so at the frozen instants about twelve of its 30 days of grace remain, for ever, and `MEDIA.md` measured every COM read and a cold start working past grace anyway. The build VM has no Office. A clone adds no component and no media - the Dependencies rule in `AGENTS.md` is untouched - and is in its source's licence state: one more unactivated Windows (and Office) of the kind the testbed already runs. |
| Identity | A clone keeps its source's computer name (`OAI-BUILD`, `OAI-INDEXED`, `OAI-UNINDEXED`), machine SID, account and password, stores and loopback mail sink. None meets another machine: no testbed VM but `OutlookAI-Exchange` has a network (every adapter here is disconnected, and the script disconnects a clone's if it is not), and PowerShell Direct finds a VM by its Hyper-V name. A new computer name would need a restart - which a frozen guest may never have - and a new checkpoint to prove. So the runners hold a clone to its source's computer name, the guest credential (its `vmName` empty) serves every clone, and a live run's opt-in is the source's computer name. The vTPM's key protector is this host's, and unwrapped on import. |
| Frozen clocks | `Export-VMSnapshot` keeps a running checkpoint's memory, so a clone of a frozen checkpoint resumes at the same instant with time sync off. `Set-GuestClockFrozen.ps1 -Verify` checks a clone against its source's `frozenClocks` record - the same checkpoint name and instant - and refuses to make a frozen checkpoint on a clone, which would part it from that record. |
| Budgets | Disk, measured at rest with the saved memory: 27.5 GB a build clone, 40.2 GB the indexed one, 26.7 GB the unindexed one (their sources' chains: 49, 109 and 94 GB) - 122 GB for the four; E: had 619 GB free before the first clone. The export of a source takes as much again until it is deleted. Memory: none while a clone rests saved; a runner starts a pool member other than the first only while `Win32_OperatingSystem.FreePhysicalMemory` covers its startup memory (6 GB build, 12 GB guest) plus 16 GB kept for the maintainer. 128 GB in the host; 52 to 64 GB available through the afternoon. |
| VM settings | `AutomaticStartAction Nothing`, `AutomaticStopAction Save`, automatic checkpoints off and Standard checkpoints, set by the script on every clone and read back; every pool member is on the idle-saver's list (`TestbedPool.ps1`). |
| Never `OutlookAI-Exchange` | In no pool, and refused by name by `New-TestbedClone.ps1`: it holds a real Microsoft 365 sign-in and device state (Q108, Q111). |

**The clones, as made** - each source's runner checkpoint exported once (`Export-VMSnapshot`, the chain
merged into one VHDX), imported per clone with `Import-VM -Copy -GenerateNewId` into its own folders,
renamed in the compatibility report before it was registered, its settings set, and checkpointed,
still saved, under the source checkpoint's name:

| Clone | From | Export | Import | At rest |
| --- | --- | --- | --- | --- |
| `OutlookAI-Indexed2` | `OutlookAI-Indexed`, `CP-22C-FROZEN-CLOCK` | 29 s | 67 s | saved, 6 CPU, 12 GB dynamic, time sync OFF; 40.0 GB |
| `OutlookAI-Build2` | `OutlookAI-Build`, `CP-03-SDK-TEST-READY-UTC` | 25 s, under the runner's lock, for both | 50 s | saved, 4 CPU, 6 GB static, time sync ON; 27.5 GB |
| `OutlookAI-Build3` | the same export | - | 35 s | the same; 27.5 GB |
| `OutlookAI-Unindexed2` | `OutlookAI-Unindexed`, `CP-16B-FROZEN-CLOCK` | 39 s, after waiting 28 minutes for a live run's lease | 54 s | saved, 6 CPU, 12 GB dynamic, time sync OFF; 26.7 GB |

The first try at the build clones waited behind six queued runs for the runner's lock, polling every 5
s like them, and lost the lock to one of them when it came free; the script now asks every quarter
second, and got it the next time.

**The proofs** - a run on each clone, naming it, before it joins its pool:

| Clone | Run | Result |
| --- | --- | --- |
| `OutlookAI-Build2` | `20261117-172008-00acbed007ec`, `-VMName OutlookAI-Build2`, this branch at `c3eeaaf` | 3,826 of 3,829 and 33 of 33 self-tests - this work's new and changed ones among them - in 17 min 40 s. The three: master's two date-bound tests, which failed on every machine from 2026-11-16 (fixed on master in `c86024e`), and `T1.AuditLogStressTests.EightWriterProcesses_OnBothRuntimes_WithTheLock_KeepEveryLineWhole_AndTheFileInTimeOrder`, its first assertion: 12 lines appended without the writer lock, after their writers waited out its 2 s - every append took 550 to 600 ms at the median there, 2.0 to 2.4 s at p99 - and 5 time inversions with them, in 1 min 35 s where it takes 40 s on a quiet machine (`TODO.md`). The four audit-log stress tests alone on the same clone 3 minutes later: 4 of 4 (`20261117-174013-00acbed007ec`). |
| `OutlookAI-Build3` | `20261117-172021-00acbed007ec`, `-VMName OutlookAI-Build3`, the same commit, at the same time | The same: 3,826 of 3,829, 33 of 33 self-tests, the same three - the stress test with 1 line without the lock and no inversion - in 19 min 11 s. |
| `OutlookAI-Build2` again | `20261117-175937-4f6159ed35e3`, NOT named - the pool took it, `OutlookAI-Build` busy, after 5 s in the queue - this branch merged with master (`dacd24c`) | **PASS: 3,829 of 3,829**, 33 of 33 self-tests, in 17 min 14 s. |
| `OutlookAI-Build3` again | `20261117-180203-4f6159ed35e3`, `-VMName OutlookAI-Build3`, `dacd24c`, beside it | **PASS: 3,829 of 3,829**, 33 of 33 self-tests, in 16 min 26 s. |
| `OutlookAI-Indexed2` | `20261117-170838-indexed-aea2679737c0`, `-VMName OutlookAI-Indexed2`, `2d97d7a` | **PASS: 127 of 127**; 0 tagged artifacts, tripwire census 0 failures, no OUTLOOK.EXE crash; `Set-GuestClockFrozen.ps1 -Verify` said FROZEN against `OutlookAI-Indexed`'s record, the clone's clock 3.3 minutes after the frozen instant; rested on `CP-22C-FROZEN-CLOCK`, saved; 31 min 36 s. |
| `OutlookAI-Unindexed2` | `20261117-174406-unindexed-00acbed007ec`, **`-Kind Unindexed`**, `c3eeaaf` - the source held by another agent's live run, the runner took the clone (6 s) | **PASS: 81 of 81**; 0 tagged artifacts, tripwire census 0 failures, no OUTLOOK.EXE crash; the frozen guard said FROZEN against `OutlookAI-Unindexed`'s record, the clone 3.6 minutes after the frozen instant; rested on `CP-16B-FROZEN-CLOCK`, saved; 17 min 37 s. The first run through `-Kind`. |

**Three build runs and four guests at once.** From 17:20 to 17:40 the two clone proofs ran beside
another agent's run on `OutlookAI-Build` and four Outlook guests (two of them this work's): the host's
CPU read 82 to 100 % in twelve samples over a minute, with 35 GB of its 128 GB available. Each build
run took 17 to 19 minutes, its tests 11 to 12, where a run alone took 9 to 10 and its tests 6 - so three
runs finished in 19 minutes that would have taken about 30 one after another, and the one test that
times eight writers against each other failed on both clones and passed alone. Memory, the one budget
the pool guards, was never short; CPU was. On 2026-11-18 the maintainer decided that a run starts
only while the host has processor time to spare, and that he can pause the testbed (Q195 (e)):
section 4.13.

### 4.7a The Office LTSC 2021 state - `CP-18B-OFFICE2021` on `OutlookAI-Unindexed3`, 2026-12-26 (question 223)

**Why this section exists.** The maintainer's own Outlook is Office LTSC 2021, and what differs between the two
versions can only be measured on both. So one clone holds a second frozen checkpoint: the unindexed guest as it is,
with Office LTSC 2021, 16.0.14334.21116, in place of LTSC 2024. Everything else of the guest stays - the profiles, the
stores, the add-in and the clock - because the removal takes Office and leaves the user's settings. It was made on
2026-12-26 in about 9 minutes, and by the lines below on 2026-12-31 in 3, on a guest built from an empty disk, where 42
live tests then passed on it, as they had on LTSC 2024.

**How it is made**, on the clone or any other unindexed guest, from its own `CP-18B-FROZEN-CLOCK`, with the disc image of
`Testbed/MEDIA.md` that holds the install files, `setup.exe` and the two configurations; from the repository's top, in
PowerShell 7:

```powershell
$vm = 'OutlookAI-Unindexed3'
pwsh -File Testbed/host/Set-TestbedLease.ps1 -VMName $vm -Minutes 60 -Reason 'the Office LTSC 2021 state'
. Testbed/host/TestbedPool.ps1
[void](Restore-TestbedCheckpoint -Name $vm -Checkpoint CP-18B-FROZEN-CLOCK -Start)
$s = Open-TestbedSession -VMName $vm -Credential (& Testbed/host/Get-GuestCredential.ps1 -VMName $vm) -Minutes 5 -Say { param($line) Write-Host $line }
Copy-Item -ToSession $s Testbed/guest/Set-GuestClockHold.ps1 C:\OutlookAI-Q5 -Force
$drive = @(Get-VMDvdDrive -VMName $vm)[0]
Set-VMDvdDrive -VMDvdDrive $drive -Path <the full path of office-ltsc2021-16.0.14334.21116.iso>
Invoke-Command -Session $s {
    Set-ExecutionPolicy -Scope Process Bypass -Force
    C:\OutlookAI-Q5\Set-GuestClockHold.ps1 -Execute          # or the clock jumps to today after an hour (section 4.5c)
    foreach ($x in 'office-remove.xml', 'office-ltsc2021.xml') {
        $p = Start-Process D:\setup.exe -ArgumentList '/configure', "D:\$x" -PassThru -Wait
        "$x ended $($p.ExitCode)"                            # 0, or 3010
    }
    Get-ItemProperty HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration | Select-Object ProductReleaseIds, VersionToReport
}                                                            # ProPlus2021Volume, 16.0.14334.21116
Set-VMDvdDrive -VMDvdDrive $drive -Path $null
while (Get-VMDvdDrive -VMName $vm | Where-Object Path) { Start-Sleep 1 }
Invoke-Command -Session $s { [DateTimeOffset]::UtcNow.ToUnixTimeSeconds() }          # frozenUnix
Remove-PSSession $s
Checkpoint-VM -Name $vm -SnapshotName CP-18B-OFFICE2021
[void](Restore-TestbedCheckpoint -Name $vm -Checkpoint CP-18B-FROZEN-CLOCK)
if ((Get-VM $vm).State -eq 'Running') { Save-VM $vm }
pwsh -File Testbed/host/Set-TestbedLease.ps1 -VMName $vm -Release -Reason 'the Office LTSC 2021 state'
```

**Its record** is the entry in `otherCheckpoints` of `OutlookAI-Unindexed` in `frozenClocks` of `Testbed/testbed.json`:
the machine, the parent, and the instant read right before the checkpoint. It stands 8 minutes later than the usual
one, beside the same hub, so its date checks are proven for 85 minutes and not for 90. `T1/FrozenGuestClockTests`
proves it with the others, and `Set-GuestClockFrozen.ps1 -Verify -Checkpoint CP-18B-OFFICE2021` holds a run to it.
Until 2026-12-31 this checkpoint had no record, and the guard held its runs to the usual one's instant.

**A run on it** names the machine and the checkpoint, and leaves the clone on its usual one:

    pwsh -File Testbed/host/Invoke-LiveTierOnGuest.ps1 -VMName OutlookAI-Unindexed3 <commit> -Checkpoint CP-18B-OFFICE2021

**A guest can also be built with LTSC 2021 from the start**, with the other image in step 4 of `Testbed/README.md`
section 1, as `OutlookAI-Fresh` was on 2026-12-30. That is a whole guest more. The switch above costs minutes, and
leaves the two versions on the same mail.

### 4.8 The leaked signing key: Windows' Root-store question and VSTO's trust entries - `OutlookAI-Unindexed2`, 2026-11-17 (Q193 follow-ups)

**Why this section exists.** The certificate that signed v1.0.0.1 to v2.3.1.111 (SHA-1
`E205060633DD7062D4F90033130542948A69D068`) leaked with its private key, and decision 193 (b) has the
installer remove it by thumbprint from every trust store. Two questions were left open: whether
removing a certificate from the user's Root store puts up a prompt - adding one does, which is why
`Installer.iss` never adds its own certificate there - and whether the VSTO trust entries that users
of v1 to v2.3.1 hold for that key still let something load. Raw results: `.work\trust-removal-runs\`
of the worktree `stream-j-leaked-key`.

**How it runs, one call per run:**

    pwsh -File Testbed/host/Invoke-TrustRemovalProbe.ps1 -VMName OutlookAI-Unindexed2 -Scenario RootStorePrompt -Execute
    pwsh -File Testbed/host/Invoke-TrustRemovalProbe.ps1 -VMName OutlookAI-Unindexed2 -Scenario InstallerCleanup -RunLevel Highest -InstallerPath <OutlookAI-v99.99.99.0.exe> -Execute

It refuses anything but an Outlook guest or its clone and a guest somebody else has leased, takes the
lease, restores the guest's frozen checkpoint (`CP-16B-FROZEN-CLOCK`), stages
`Testbed/guest/Measure-TrustRemoval.ps1` beside `Register-InteractiveTask.ps1`, runs it in session 1 at
`-RunLevel Limited` - not elevated, medium integrity, the token a per-user installer gets; the
installer scenario on these guests needs `Highest`, below - fetches its JSON, and restores the
checkpoint, saves the guest and releases the lease on every path. Every run
below ended that way: `CP-16B-FROZEN-CLOCK` restored, `OutlookAI-Unindexed2` Saved, the lease released.
The guest: Windows 11 Pro 25H2, build 26200.8037 (its registry still says "Windows 10 Pro", as every
Windows 11 does), nl-NL date formats.

**1. Removing a certificate from the user's Root store asks - every time - and waits for the answer.**
`-Scenario RootStorePrompt`, three runs (`effab8b`, `1e2735f` and `c9932ea`; the last two watch each
prompt until it is shown, the last also writes the certificate's registry key back). A throwaway
certificate, made in memory with no store involved, went into the user's Root store and out again
through certutil started exactly as `Installer.iss`'s `Exec` starts it: the 32-bit
`SysWOW64\certutil.exe` a 32-bit setup reaches, `STARTF_USESHOWWINDOW` with `SW_HIDE`, a console of
its own, `CREATE_DEFAULT_ERROR_MODE`. After each case the probe read whether Windows lists the
certificate, whether it builds a trusted chain for it, and whether `ProtectedRoots` - the list of
roots the user has confirmed, under `HKCU\Software\Microsoft\SystemCertificates\Root`, which only the
system writes - names it. The third run, case by case:

| Case | What Windows showed | Answer | certutil exit | Afterwards |
| --- | --- | --- | --- | --- |
| `-user -store Root <thumbprint>`, not there | nothing | - | `0x80090011` (not found) | - |
| `-user -addstore Root <file>` | **Security Warning**, Yes and No, **No the default** | No | `0x800704C7` (ERROR_CANCELLED) | not added |
| the same | the same | Yes | 0 | listed, trusted, in ProtectedRoots |
| `-user -store Root <thumbprint>`, there - the check `Installer.iss` made | nothing | - | 0 | - |
| `-user -delstore Root <thumbprint>`, as `Installer.iss` runs it | **Root Certificate Store**, Yes and No, **No the default** | No | `0x800704C7` | kept, still trusted |
| the same, left 120 s | the same | none for 120.2 s, then No | `0x800704C7` at 121 s | after 120 s the question was still up and shown and certutil still waiting |
| the same, started `SW_SHOWNORMAL` | the same, and certutil's console window | No | `0x800704C7` | kept |
| the same as the first removal | the same | **Yes** | 0 | gone, untrusted (`UntrustedRoot`), **out of ProtectedRoots** |
| its key written back - what any program running as the user can do | nothing | - | - | Windows took it straight back out: within 3 s neither listed nor in the registry, untrusted |
| the key deleted under `...\Root\Certificates`, no certutil | nothing | - | (0.01 s) | gone, untrusted, `certutil -user -store Root` says not found - **but ProtectedRoots still names it** |
| its key written back after that | nothing | - | - | **listed and trusted again, with no question** |

Every removal certutil was asked for in the three runs - thirteen - put the question. The texts, exactly (the subject, dates,
serial number and thumbprints are the certificate's own; this guest writes dates in Dutch):

    Root Certificate Store
    Do you want to DELETE the following certificate from the Root Store?

    Subject : OutlookAI trust-removal probe 20261003-165043
    Issuer : Self Issued
    Time Validity : vrijdag 2 oktober 2026 to maandag 2 november 2026
    Serial Number : 023BC087 D37D5175
    Thumbprint (sha1) : F0974E85 F3A623F2 C591DC81 2E229C3A F102DDF7
    Thumbprint (md5) : B981942A 0EB60398 9F6A23DE 5A38703E
                                                                     [Yes]  [No]

    Security Warning
    You are about to install a certificate from a certification authority (CA) claiming to
    represent:

    OutlookAI trust-removal probe 20261003-165043

    Windows cannot validate that the certificate is actually from "OutlookAI trust-removal probe
    20261003-165043". You should confirm its origin by contacting "OutlookAI trust-removal probe
    20261003-165043". The following number will assist you in this process:

    Thumbprint (sha1): F0974E85 F3A623F2 C591DC81 2E229C3A F102DDF7

    Warning:
    If you install this root certificate, Windows will automatically trust any certificate issued
    by this CA. Installing a certificate with an unconfirmed thumbprint is a security risk. If you
    click "Yes" you acknowledge this risk.

    Do you want to install this certificate?
                                                                     [Yes]  [No]

For the leaked certificate the subject is the name of the computer and user it was made on, and the
issuer "Self Issued".

- **Whose window, and seen or not.** Each question is a `#32770` dialog of certutil's own process,
  and it is shown although certutil starts with `SW_HIDE`. The first run read every dialog the moment
  it existed and found two of its four removal questions not yet shown; the second and third watched,
  and all fifteen questions there - nine removals, six additions - were shown, 0.01 to 0.38 s after
  they existed. It took the foreground in 8 of those 15.
- **No timeout seen.** After 120 s the question was still up and shown, and certutil still waiting.
- **UI Automation reads it but cannot press it.** The probe's UI Automation sees the dialog's buttons
  as `ControlType.Pane` with no `InvokePattern` (the probe is 64-bit and certutil 32-bit; whether that
  is why was not tested), so it answered with the dialog's own `WM_COMMAND` - the message a click
  sends - and its JSON says so for every answer.
- **ProtectedRoots is the difference between the two ways out.** After a confirmed removal Windows
  removes a root written back by hand within seconds; after the registry route the stale entry makes
  the same write a trusted root again. For the leaked certificate that write would quietly bring back
  a root whose private key anyone has.

**What that meant for `Installer.iss` as decision 193 (b) left it** (`2b304f4`): wherever the
certificate was in the user's Root store, every install, update and uninstall started
`certutil -user -delstore Root` hidden and did not wait. So Windows' question appeared with no word
from OutlookAI - after a silent auto-update too, when the user had only closed Outlook - stayed up
until answered, and every later update put another. Its default is No.

**The change** - `Installer.iss` `RemoveCompromisedCertificateFromUserRoot`, pinned by T1
`InstallerCompromisedCertificateTests`:

- it acts only when the certificate's key is in the user's OWN Root store,
  `HKCU\Software\Microsoft\SystemCertificates\Root\Certificates\<thumbprint>` - not when certutil's
  view of the user's Root, which also lists the computer's roots, shows it, because this user could
  not remove one of those - and no longer starts a certutil to find out;
- an interactive install or uninstall first says why - since 2026-12-28 as *"Windows now asks whether
  to delete an old OutlookAI certificate (thumbprint E2050606...) from your trusted root
  certificates. Please answer Yes: its private key has leaked. The window that asks is titled Root
  Certificate Store."* - then runs the same certutil and waits for the answer;
- a silent run - every auto-update is `/SILENT` - neither asks nor waits: it logs that the certificate
  is there and leaves it for the next interactive install or uninstall. Chosen over the registry route
  for the ProtectedRoots result above, and over the unexplained question for the reasons in the
  paragraph before. The maintainer has not decided this yet (stream J's report has the options).

The computer's stores, cleaned when setup runs elevated, were not measured here: no question is
known for them, and `Installer.iss` still checks and removes them without waiting.

**2. VSTO's trust entries for the leaked key let anything signed with it load from their folder, unasked.**
Clicking Install on Office's "Publisher cannot be verified" prompt for v1.0.0.1 to v2.3.1.111 left an
entry under `HKCU\Software\Microsoft\VSTO\Security\Inclusion\<guid>`. What it holds and what it does:

| Source | What it says |
| --- | --- |
| Microsoft Learn, *Trust Office solutions by using inclusion lists* | "A valid inclusion list entry has two parts: a path to the deployment manifest, and the public key used to sign the solution. After a solution is added to the inclusion list, it is considered trusted. When the Office solution runs, the Office application compares the public key in the inclusion list with the signing key in the deployment manifest". The lists are per user. |
| Microsoft Learn, *Grant trust to Office solutions* | "If the end user grants trust to the solution, an inclusion list entry is created that contains a URL and a public key to store this trust decision. When a trusted customization is run later, the end user is not prompted again." |
| The v10 runtime's own code, `Microsoft.VisualStudio.Tools.Office.Runtime.dll`, read with the Windows SDK's `ildasm` | `OfficeAddInDeploymentManager.VerifyAddInTrust`: the deployment manifest's strong-name signature must be valid; an Authenticode `TrustStatus` of `Trusted` (3: a publisher certificate in Trusted Publishers that chains to a trusted root) trusts it outright; otherwise `OfficeAddInTrustEvaluator.IsManifestInUserInclusionList(location, key)` decides, and only when that is false does the prompt appear - and Install writes `UserInclusionList.Add(location, StrongNameSignature.PublicKey.ToXmlString(false))`. `UserInclusionList.Contains` takes the entries whose `Url` equals the location as a URI and is true when `AddInSecurityEntry.Equals` holds: the URIs equal, and the two keys' `FromXmlString` + `ExportCspBlob(false)` bytes equal. Nothing reads the certificate's subject, dates or chain. `Add` first removes every entry for the same URL; `OnAddInUninstalled`, VSTOInstaller's uninstall, removes the entry for its URL. It reads `Registry.CurrentUser` only: there is no machine-wide list. |
| Measured here, section 4.5 item 1 | A frozen guest loaded an add-in whose manifests a not-yet-valid certificate had signed, through its inclusion entry, with no prompt. |
| Measured 2026-11-17 with that comparison on .NET Framework 4.8, the runtime's CLR | The leaked key's `<RSAKeyValue>` as .NET writes it against the same key with the base64 broken over lines, with a default namespace, with a `ds:` prefix, and with Exponent before Modulus: **equal**, all four. With a leading zero byte on the modulus, or another exponent: **not equal**. |

So: **yes.** An entry is a location and a public key, and the runtime trusts any add-in at that
location whose deployment manifest that key signed, without reading the certificate around it.
Anyone can make such a manifest with the leaked key, so an entry for it turns "can put files in that
folder" into "code runs in Outlook with no prompt". For a release user the folder is
`%LOCALAPPDATA%\OutlookAI\Setup`: every release from v1.0.0.1 shipped as an installer that unpacked
there and ran the VSTO installer on the `OutlookAI.vsto` in it (the README of the time spoke of a zip
and `setup.exe`; the release workflow published only the installer). A developer's build folders hold
entries too, which Visual Studio's own build writes.

Who still holds one: the current installer uses the same folder, so the entry is replaced the first
time the user accepts a newer release's prompt there (`Add` removes the same URL first), and the
VSTOInstaller uninstall every v2 installer ran first removed it as well. What survives is the entry of
a user who never accepted a newer prompt - still on v2.3.1 or older, or who answered Don't Install -
and a developer's. The maintainer's workstation, read only, 2026-11-17: two entries, neither for the
leaked key; the one for the installed release's folder holds the current 2048-bit key.

**The change** - `Installer.iss` `RemoveCompromisedTrustEntries`, on every install, update and
uninstall, before the certificate stores: every subkey of the Inclusion key whose `PublicKey`, with
its spaces, tabs, carriage returns and line feeds taken out, contains the leaked key's modulus is
deleted. The modulus is `#define CompromisedKeyModulus` - 1024 bits, read from the public certificate,
which stays out of the repository - pinned in T1 `InstallerCompromisedTrustEntryTests` by its SHA-256
`5C1D4C01B1E620EA2A41967C0272868B8EDA368F01E563778E8ABD42C9C724C3`. The `Url` is never read. The
T1 class runs the rule, its white space read out of the Pascal, over the five spellings above.

**The installer, run.** `-Scenario InstallerCleanup` with the testbed build of `9fa5269`
(`Testbed/host/Publish-AddInPayload.ps1`; `Installer.iss` as merged), on `OutlookAI-Unindexed2`, run
`dda47af` - **PASS**. Before each round the probe planted five entries: the leaked key spelled
canonically at the install folder, broken over lines with a namespace in a Downloads folder, and with
a `ds:` prefix and Exponent first elsewhere; another key in that Downloads folder; one with no
`PublicKey`. The installer, `/VERYSILENT`: exit 0 in 14.8 s, the three leaked-key entries gone, the
other two kept and so was the trust entry the guest's add-in already had; its log names each removal
("Removed the VSTO trust entry <guid>, which trusted the compromised key."). Then the uninstaller it
registered, `/VERYSILENT`, against five fresh entries: exit 0 in 3.3 s, the same three gone and the
rest kept, the registration gone. Two earlier runs did not count. At `-RunLevel Limited` the
uninstaller ended with exit 1 after two minutes having done nothing, while elevated it worked; this
guest's add-in was first installed from an elevated task (`Install-OutlookAIAddIn.ps1 -Phase
Install`), and the likeliest reading - not tested further - is that its uninstaller asked Windows for
elevation and nobody answered. That run's probe then stalled writing its JSON - the setup log's lines,
read with `Get-Content`, carried objects `ConvertTo-Json` walked to 2.8 GB - and was ended by writing
its job's exit file by hand, after which the driver restored and saved the guest as on every run; the
probe now reads logs as plain strings. And the probe once read the uninstaller's log while the
uninstaller's second phase, `_unins.tmp`, still held it open, before it learned to wait for the log
and the registration; that log shows the same three removals.

**Not measured:** the leaked certificate itself - a throwaway stood in for it, in the same store with
the same command and the same thumbprint-addressed removal, so that no copy of the leaked one went
anywhere; the computer's stores; an install run with administrator rights on purpose; another Windows
build. Nothing here loaded an add-in through an entry: that the runtime trusts an entry's key without
the certificate is the IL above and section 4.5's measurement.

### 4.9 Folder IDs on the Exchange VM: the store entries, an ID no folder has, the index's newest rows - `OutlookAI-Exchange`, 2026-11-18 (stream K)

**Why this section exists.** Folders and stores addressed by ID (Q131-Q136) left four follow-ups open, and
run 6 of section 4.4a found three more on this VM. Three of them needed facts only this VM's Outlook has.
`Testbed/guest/Measure-FolderIdResolution.ps1` read them, READ-ONLY - property reads, `GetRootFolder`,
`GetFolderFromID` and `Restrict`, and a `SELECT` against the index - in session 1 at `-RunLevel Limited`,
attached to the Outlook already running there (pid unchanged since run 6), from a scratch copy in
`C:\OutlookAI-StreamK` that a host-side driver removed again with its scheduled task. Five runs, each under
its own lease, the VM resumed from and saved back to the state run 6 left, nothing restored, nothing written
in either mailbox. Names, StoreIDs, UIDs, entry ids and subjects were compared through short hashes and never
printed. Outlook: 16.0.17932, one Explorer open, `ExchangeConnectionMode` 700 (cached, connected).

**The three store entries.** Store 1, the real mailbox (`ExchangeStoreType` 0, cached); store 2, the test
account's own store (4, cached); store 3, the online entry Exchange automapped for the test account through
the real mailbox's Full Access (1, not cached). **Stores 2 and 3 carry one `StoreID`, byte for byte, and top
folders with one provider UID** - so every ID made from the mailbox's identity names both: the T ID store 3
had and the S ID store 2 had alike.

**Reading a top folder** (`Store.GetRootFolder()` and its `EntryID`, each pass on a store object fetched
afresh, as `GetStoreDetails` does): store 3's first read 2.3-2.8 ms and later reads 2.2-3.0 ms; stores 1 and
2 2.1-3.5 ms after a first read of up to 49 ms (the probe process's own first call). This Outlook has a
window, and its folder pane holds every store's top folder open, so these are warm reads; the cold read and
the one while the server is unreachable are below.

**Opening a folder ID.** Each store's top-folder id opened with `GetFolderFromID` alone and beside every
store's `StoreID`, twelve ways: store 3's id opened IN STORE 2 every time, whatever `StoreID` was passed; the
others in their own store. **An id no folder has** - a top-folder id with its six counter bytes set to `FF`,
as `T2/LiveIds.UnknownFolderIdIn` builds it - opened too, in every form, in the cached entry (store 1's in
store 1, stores 2's and 3's in store 2): the asked-for id, an empty name, `DefaultItemType` 0, no items, no
parent with an entry id, and `MAPI_E_NOT_FOUND` for `PR_PARENT_ENTRYID`, `PR_RECORD_KEY`, `PR_FOLDER_TYPE`,
`PR_SUBFOLDERS` and `PR_CONTENT_COUNT`, every one of which a real top folder carries. Three seconds after the
VM resumed, before Outlook had reconnected, the same ids were REFUSED instead - `MAPI_E_NETWORK_ERROR` after
26 s with the id alone, at once with a `StoreID` - so the stand-in comes from the server's side of cached
mode. Described, the stand-in read as the top of the store, which is why run 6's search scoped to it answered
for the whole mailbox.

**The test account's newest index rows** (the hub's one index root after the runner's rebuild, newest received
first, rows with a conversation id, as `LiveMailServiceTests.Thread_IndexPath_AndComFallback` picks its seed):
all twenty were `IPM.Appointment` rows in `Calendar/United Kingdom holidays`, `System.Kind`
`calendar|communication`. An appointment has no `ReceivedTime`; its `CreationTime` was 0.0-1.8 s from the
row's `System.Message.DateReceived`, and each subject came back two to five times - one holiday a year -
the occurrences created tenths of a second apart. So the locator, which matched on `ReceivedTime`, found
none of them, and a match on creation time within its five seconds needs the nearest, not the first.

**What was built on it** (`QUESTIONS.md` decision log, 2026-11-18): every store's top folder is read and every
store has the 28-character S ID; one mailbox in two entries is listed and resolved once, through its cached
entry, and `outlook_health` calls the online one a second view (decision 207 (b)); a folder without a record
key is no folder; and the locator matches an item without a `ReceivedTime` on its `CreationTime`, nearest
first.

**The cold read, and a read with the server cut (Q216 (5), 2026-12-15, stream E2).** Decided on the
maintainer's behalf on 2026-11-30, (1) then (5): the exception for an Outlook that says it is offline or
disconnected stays, and a cold read is measured at the next session that restarts Outlook anyway. The probe
gained `-StartWithNoWindow` - with no Outlook running, it starts one through the class factory, as
`OutlookAutomation.CreateApplication` does, logs on to the default profile as `OutlookComSession` does, waits
for the store list to stand still, and times each store's first top-folder read - and `-HostCut <folder>`, a
read with the server unreachable: between two markers in that folder, the host disconnects the VM's network
adapter. After runs 11 and 12 of section 4.4a, under the same lease: a graceful restart
(`host/Restart-Guest.ps1 -Execute`), 240 s of uptime, Defender brought up to date, then the probe in session 1
at `-RunLevel Limited`, `-Section Roots -Repeat 2 -StartWithNoWindow -HostCut <folder>`, READ-ONLY. (A first
attempt a minute earlier never started: the guest-side job that runs the probe's task met the guest's script
policy. No Outlook was started and nothing cut or read, and the second attempt ran on the same restart.)

1. **The start.** The class factory started Outlook with no window - no explorer - in 4.3 s. Both accounts
   read `ExchangeConnectionMode` 400 at first and 700 once the store list had stood still: all three stores
   from the first reading, 21 readings a second apart.
2. **The cold read**, each store's first `GetRootFolder()` and `EntryID` in an Outlook that had opened no
   folder: store 3, the online automapped entry, **2.2 ms**, and the reads `GetStoreDetails` always makes before
   it 2.6 ms; store 2 3.0 ms; store 1 42.4 ms, the probe process's first call. Later passes 2.0-2.7 ms.
3. **The cut.** The host disconnected the adapter and signalled the probe within a second. Outlook did not
   notice in the two seconds the reads took: the namespace and both accounts still read 700, not offline.
   Store 3's top folder read in **2.4 ms**, later passes 2.5-3.0 ms, every other store 2.1-3.8 ms. No read
   waited.
4. **The reconnect.** The adapter was connected again two seconds after the cut, and the guest reached the
   server's port 443 a second later. By then Outlook had noticed: both accounts read 400, and the reads took
   1.1-1.9 ms. The Outlook with no window ended once the probe released it; run 13 of section 4.4a started
   Outlook again, and its sign-in preflight passed.

**What it means.** On this VM the store list's read of an online entry's top folder costs what a cached
store's does, cold and with the server cut, and did not wait in the three reads of each phase: the 26 s
above belong to `GetFolderFromID` of an
id no folder has. Both reads were local - with the wire cut, no round trip to the server answers in 2.4 ms -
and this VM's one online entry is the automapped twin of the cached test mailbox, whose folder ids open in the
cached entry (above).

**A mailbox with no cached twin (2026-12-29).** The same probe, READ-ONLY, on the second Outlook profile of section
4.21, where the test account's mailbox is somebody else's, with `CacheOthersMail` 0, so that Outlook does not cache it
(`cached=False`, and no other entry of that mailbox), Outlook started with no window after a restart of Windows:

| The top folder of the mailbox Outlook does not cache | First read | Later reads |
|---|---|---|
| in an Outlook that had opened no folder | **225.5 ms**, and 22.9 ms for the reads before it | 2.6 to 3.7 ms |
| the adapter disconnected; Outlook still said 700, connected | 4.1 ms | 2.6 to 6.3 ms |
| connected again; Outlook said 400 | 2.1 ms | 1.6 to 22.4 ms |

The cached mailbox beside it read in 43.1 ms, the probe process's first call, and in 2.4 to 13.4 ms after that. So the
store list pays a quarter of a second for such a mailbox, once in each Outlook, and after that Outlook answers from what
it holds, also with the server gone. A first read of such a mailbox while the server cannot be reached was not measured:
for that the exception stays as built.

### 4.10 Waiting runs that ask Hyper-V nothing - every testbed VM, 2026-11-18

**Why this section exists.** At about 04:10 on 2026-11-18 the maintainer's PC lagged. Another session
traced it: a 15-second WMI-Activity trace counted 492 WMI operations, 32 a second, 91 % of them in
`root\virtualization\v2` - `Msvm_SummaryInformation` enumerations and `Msvm_VirtualSystemSettingData`
reads and associations, which is what `Get-VM` produces - and 26 reads of `Win32_OperatingSystem`, all
from runner processes: eighteen alive, at most eight of them running. A queued build run asked `Get-VM`
about every pool member every 5 s, and the host's free memory of `Win32_OperatingSystem`; a live run
given `-Kind` asked `Get-VM` and `Get-VMSnapshot` about every guest of its kind every 30 s; a running
build run asked `Get-VMIntegrationService` for its heartbeat every second and its guest how far it got
every 3 s, and a live run its heartbeat every 3 s; and a live run opened a PowerShell Direct session of
its own, by the guest's name, for every guest call - nine in a run of one test class that morning.

Stream W measured where Hyper-V's share goes (`.work\w-vm-state\` of the main checkout): its WMI
provider runs inside vmms.exe, so those calls cost vmms and the WMI service - about 0.2 to 0.6 of a
logical processor between them that night. `Get-VM` costs 4 WMI operations, its startup memory 12,
`Get-VMIntegrationService` 23 and `Get-VMSnapshot` 41, and the enumeration of `Msvm_SummaryInformation`
every Hyper-V cmdlet starts with cost vmms 0.8 s of processor time when asked for everything. Stream W
put most of WmiPrvSE's 3.4 to 3.8 processors that night on other programs listing processes; the
runners' share of WmiPrvSE was their memory read, measured below. Two sources the runners do not use were
timed the same morning: the Host Compute Service's list of running machines, 0.2 to 0.3 ms a call, and the
hypervisor's partition counters through one kept query, 0.8 to 1.3 ms, where the narrow query by id took 17 to
33 ms. They were left unused (decided 2026-12-28): a run looks only every 2 s.

**What changed** (`Testbed/host/TestbedPool.ps1`'s banner says how). A run that waits holds a ticket
in `%SystemDrive%\OutlookAI-Testbed\queue\` and tries only the VMs no earlier ticket wants, first come
first served - another session's run had lost the race for a build VM to newer runs for over an hour.
It tells a free VM from its lock and lease files and the host's memory from kernel32's
`GlobalMemoryStatusEx`, asks Hyper-V what it must - which of its VMs exist, their ids, their startup
memory - once, before it waits, and sleeps on a FileSystemWatcher until a lock's owner file, a lease or
a ticket changes, or 30 s pass. A run that runs reads its VM's state and heartbeat with one narrow CIM
query each, by the VM's id, on one DCOM session kept for the process (`Msvm_ComputerSystem.EnabledState`,
`Msvm_HeartbeatComponent.OperationalStatus`), the heartbeat every 2 s while the VM comes up; it asks
its guest how far it got every 15 s; and a live run makes its own guest calls over one PowerShell
Direct session, opened by the guest's id, each call starting as a session of its own did - with no
exit code left by the call before it. A VM that runs is saved before a checkpoint is restored over it:
in another session's runs a restore over a running guest left it out of PowerShell Direct's reach for
six minutes. The janitor waits on its run's process handle instead of looking every 10 s, the clone
maker waits at the head of the queue instead of asking for the build VM's lock every quarter second,
and the idle-saver reads the leases first and asks Hyper-V about the unleased VMs in one narrow query.

**Measured: the WMI operations.** WMI-Activity traces of 15 s, by the 04:09 session's method (`logman`
with the `Microsoft-Windows-WMI-Activity` provider, `tracerpt`, operations counted per client
process), run as a member of Performance Log Users; raw data in `.work\q-wmi\` of the worktree
`stream-q-testbed-load-limit`:

| When | What was waiting | WMI operations | WmiPrvSE |
| --- | --- | --- | --- |
| 04:09, the other session | eighteen runners, at most eight running | 492 in 15.5 s, 32 a second, 91 % in `root\virtualization\v2`; 26 reads of `Win32_OperatingSystem` | about 5 cores |
| 05:05, before this change | four queued build runs and a live run of agents' branches, on runners from before it | 155 in 14.5 s, 11 a second, 85 % in `root\virtualization\v2`: 28 to 35 from each queued build runner - about 2 a second each - and 18 from the live run | 3.9 cores |
| 05:29, after the first cut of it, beside runs on runners from before it | this branch's runners: a build run queued behind another of them, the build run ahead of it running its suite, and a live run staging its guest; and four queued build runs of agents' branches on runners from before the change | 139 in 15.7 s, 9 a second: none from this branch's queued run and none from its running build run; 4 from its live run - one VM looked up by name as it started the guest; and 30 to 34 from each of the four older queued runners, 124 in all | 3.2 cores |

**Measured: what a waiting run costs the host.** Paired 60-second windows between 06:06 and 06:29,
three rounds each, of the processors busy in vmms.exe, the WMI service's svchost and every WmiPrvSE
(the `Process V2` counters, by process id), with three waiters started as background jobs or none
(`.work\q-wmi\cost-waiters.ps1` and `cost-split.ps1`). An old waiter did what a queued build run did
every 5 s before this change - `Get-VM` for each of the three build VMs, the startup memory of two of
them, and `Win32_OperatingSystem` for each of those two; a new one a turn of this change on a scratch
queue and scratch locks, then `Wait-TestbedChange`. The means of three rounds, in logical processors:

| Three waiters | vmms | WMI service | WmiPrvSE |
| --- | --- | --- | --- |
| none, the first run | 0.07 | 0.27 | 3.06 |
| the old way | 0.14 | 0.45 | 4.09 |
| the new way | 0.06 | 0.27 | 3.08 |
| none, the second run | 0.06 | 0.33 | 3.41 |
| the old way's `Get-VM` calls alone | 0.14 | 0.39 | 3.44 |
| the old way's `Win32_OperatingSystem` reads alone | 0.05 | 0.40 | 4.30 |

So a queued build run on a runner from before this cost the host about 0.43 of a logical processor:
0.34 in WmiPrvSE, 0.06 in the WMI service and 0.02 in vmms. Nearly all the WmiPrvSE share was its
memory read - a `Win32_OperatingSystem` read took 1.2 to 1.7 s, and the reads alone cost WmiPrvSE 0.3
of a processor a waiter - and the `Get-VM` calls cost vmms and the WMI service about 0.04 a waiter. A
run that waits the new way costs nothing these counters tell from no run at all.

So WmiPrvSE moves too, by what the runners' memory reads cost it, and no further: the rest of its
load is other programs'. At the rate measured here, the 26 reads of the 04:09 trace come to about two
of its five processors - an estimate, as the cost of a read depends on what else the host is doing.

### 4.11 Draft attachment paths that crash Outlook - `OutlookAI-Unindexed2`, 2026-11-18 (stream P2)

**Why this section exists.** save_attachment's live name test once attached files to a draft from `\\?\`
paths - `CON.txt` and a name ending in dots and spaces - and OUTLOOK.EXE died with an access violation inside
`Attachments.Add` (run `20261118-050200-unindexed-d0ab66fafd11`, in stream P's worktree). The draft tools hand
Outlook any path `DraftAttachments.Validate` accepts, and that path passed every check there, so an agent could
end the user's Outlook with one draft call. Whether the prefix or the name did it was not known.

**The measurement.** A probe test, never merged (`T2.LiveDraftAttachmentPathProbeTests`, commit `72f8163` on the
stream's branch), made one tagged hub draft per path through
`LiveOutlookTestMailer.SaveTaggedDraftWithAttachments` - Outlook's own `Attachments.Add(path)`, the call the draft
tools make - and logged what the validation said first, whether the OUTLOOK.EXE that took the call survived, and,
for a draft Outlook made, the attachment's name and whose content it held, saved back through save_attachment. Run
`20261118-063303-unindexed-2eb600ea1ead` on `OutlookAI-Unindexed2`, crash dumps armed, Outlook 16.0.17932.20996 on
Windows 10.0.26200. The validation of the day accepted all ten paths:

| # | The path | What Outlook did |
| --- | --- | --- |
| 1 | an ordinary file, by its ordinary path | attached it, holding the file's own content |
| 2 | an alternate data stream of it, `p2-plain.txt:p2stream` | refused: `0x80070002`, "File name or directory name is not valid." |
| 3 | a file called `CON.txt`, by its ordinary path | refused: `0x80070057`, "Value does not fall within the expected range." |
| 4 | a path of 304 characters | refused: `0x80070003`, "Path does not exist. Verify the path is correct." |
| 5 | the ordinary file through `\??\C:\...` | attached it, holding the file's own content |
| 6 | the ordinary file through `\\.\C:\...` | attached it, holding the file's own content |
| 7 | the ordinary file through `\\?\C:\...` | crashed |
| 8 | a name ending in dots and spaces, through `\\?\` | crashed |
| 9 | `CON.txt` through `\\?\` | crashed |
| 10 | the 304-character path through `\\?\` | crashed |

Case 3 shows too that the guest's Windows keeps `C:\...\CON.txt` as an ordinary file: the validation read its 51
bytes back through the ordinary path. By Microsoft's naming rules, Windows 10 reads that path as the console.

**What the dumps say** - all four, and P's: `access violation (0xC0000005)` READING address 0 at
`OUTLOOK.EXE+0x1504005`, reached from the incoming `IDispatch::Invoke` of `Attachments.Add`. The faulting code is
`mov rax,[rcx]; mov rax,[rax+0x90]; call ...` with `rcx` 0 - a method called through a null interface pointer -
and `rax` still held `0x800C000E`, URL Moniker's `INET_E_SECURITY_PROBLEM`, from the call before. Which call
failed is not known: Office publishes no symbols for this build (4.6). So the crash is the `\\?\` prefix,
whatever the file is called, and nothing OutlookAI could do inside the call would prevent it. Each crashed
Outlook exited with `0xE0000002`, and the next case started a new one. One dump is kept whole,
`OUTLOOK.EXE.5172.dmp` (case 7), with the report beside each of the four in the run's `dumps\`; the other three,
about 800 MB each, were deleted for disk space once read.

**The fix** (`McpServer/OutlookAI.Core/Services/DraftAttachments.cs`). `DraftAttachments.Validate` refuses, on the
text and before the disk is asked: a `\\?\` path, with either separator and `\\?\UNC\` too, naming its ordinary
path; a file named after a Windows device, by the rule `manage_signature` and save_attachment use
(`WindowsFileNames`); a `:` that is not a drive letter's; and, once Windows has made the path full, one longer
than 259 characters. `\\.\C:\...` and `\??\C:\...` stay accepted, as measured. The rest of the device namespace -
a pipe, a device, a volume, a share reached through it - names no file on a drive and is refused without a
measurement, and so is a `\??\` path to a name ending in a dot or a space, which only such a path can reach.
Each refusal says what to give instead, and the draft tools' `attachments` description lists them (Q157 (a)).
`T1/DraftAttachmentsTests` and `T1/WindowsFileNamesTests` hold every spelling, `T3/SoakBatchCCiToolShapeTests`
the refusal over stdio on all five tools, and `T2/LiveDraftAttachmentPathTests` the real Outlook.

**After** - run `20261118-071558-unindexed-6ffdf4d09153` on `OutlookAI-Unindexed`, commit `6692e43`: 5 of 5
passed, no crash. In `LiveDraftAttachmentPathTests` new_draft refused nine paths, each beside an ordinary file:
the ordinary file, `CON.txt`, the dotted name and a 260-character path through `\\?\`; `CON.txt`, the stream and
the 260-character path by their ordinary paths; the dotted name through `\??\`; and `\\.\pipe\...`. Each came
back with its reason above, no draft was made - a count of the refused calls' subject found none - and the same
OUTLOOK.EXE kept running. A draft made with the ordinary file, files through `\\.\` and `\??\`, and a file whose
path is exactly 259 characters held all four, each at its own size; update_draft then refused a `\\?\` path, and
the draft kept its four files. save_attachment's two folder tests and the two attachment tests of
`LiveUpdateDiscardTests` passed on the same run.

### 4.12 The .NET 11 SDK beside .NET 10 - the build pool, both Outlook guests and the Exchange VM, 2026-11-18 (Q172)

**Why this section exists.** The maintainer moved OutlookAI to .NET 11 on 2026-11-18 (Q172). Nothing
on .NET 11 can be tested before the checkpoints a runner restores carry the .NET 11 SDK, and while
every branch moves, the ones still on .NET 10 have to keep building. `Testbed/MEDIA.md`, "The .NET
SDK", has the installers; the steps for a build VM were: the checkpoint of .NET 10 restored, both SDKs installed by
`Install-DotnetSdk.ps1`, a restart, its `-Verify`, and the new checkpoint of the running, settled VM. Raw logs: `.work\dotnet11\runs\` of the worktree
`stream-u-dotnet11-runtime`, one folder per VM, each with its driver's `driver.log` and `record.json`.

**Checked first, on the host:**

| Check | Finding |
| --- | --- |
| The media | `dotnet-sdk-11.0.100-win-x64.exe`, 236,244,816 bytes, and `dotnet-sdk-10.0.404-win-x64.exe`, 218,476,784 bytes, downloaded from `builds.dotnet.microsoft.com`; each SHA-512 equal to the one in Microsoft's release metadata (11.0.0 and 10.0.15); Authenticode valid, signed by `CN=.NET, O=Microsoft Corporation` with a certificate valid from 2026-04-16 - before every frozen guest's clock, which section 4.5 named as unmeasured |
| What SDK 11 needs to build .NET 10 offline | its bundled versions file: `TargetingPackVersion="10.0.15"` and `AppHostPackVersion="10.0.15"` for `net10.0`. A restore of every project of the main branch with an empty pack folder fetched four packages beyond the 54 the feed holds, each 10.0.15: `Microsoft.NETCore.App.Ref`, `Microsoft.NETCore.App.Host.win-x64`, `Microsoft.WindowsDesktop.App.Ref`, `Microsoft.AspNetCore.App.Ref` - 26.6 MB as packages. SDK 10.0.401 carries 10.0.12, so on an offline guest SDK 11 cannot build a .NET 10 branch beside it alone |
| The main branch, built by SDK 11 on the host | `dotnet build` of the test project, Release: 0 warnings, 0 errors, 44 s - the host has had only SDK 11 since 2026-11-13. Retargeted to `net11.0-windows` (a scratch copy), the same, with the security analysers at `11.0-all` too |
| The base feed | 54 packages before and after expanding a feed staged from `4d0aaf8`: the restore graph has not moved since `35c152c` |

**The build pool: `CP-04-SDK11-TEST-READY-UTC` on each member, one at a time.** Each under the
runner's lock and a lease, by a driver that waited for the member's executing run to end, took the
lock and then the lease, wrote the runner's owner file, and put the VM back on `CP-03` and saved it on
any failure. The first member copied everything over PowerShell Direct, the later ones
from a disc image.

| Member, in order | Waiting for its run | Staging the installers | 10.0.404, `-Execute` with its verify | 11.0.100, the same | Restart | `-Verify` | Settle | `CP-04-SDK11-TEST-READY-UTC` taken | Proving restore, host minus guest | Rests |
| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |
| `OutlookAI-Build3` | 6 min 30 s | PowerShell Direct, 168 s | 14 min 09 s | 7 min 41 s | 2 min 31 s | 3 min 43 s | 11 min 51 s | 2026-11-18T03:56:59Z | 0.7 s | Saved |
| `OutlookAI-Build2` | 18 min 32 s | disc image, 26 s | 9 min 00 s | 5 min 06 s | 1 min 40 s | 1 min 27 s | 3 min 05 s | 2026-11-18T04:48:48Z | 0.3 s | Saved |
| `OutlookAI-Build` | 8 min 57 s | disc image, 20 s | 7 min 45 s | 4 min 04 s | 1 min 17 s | 1 min 03 s | 4 min 13 s | 2026-11-18T05:32:15Z | 0.2 s | Saved |

Each member was out of the pool only from its "holding" to its "Rests": runs that came while one was
being made took the other two. **Two things went wrong and were put right.** The first try on
`OutlookAI-Build2` stopped itself 23 s after its restore: its check that the disc was out read the
drive before Hyper-V had applied the eject, so it put `CP-03` back, saved the VM and gave it to the
next run within 30 s; the driver now waits up to 20 s for an eject to show. And on `OutlookAI-Build`
a queued run took the runner's lock in the second the run before it let go, though the driver asked
every quarter second; the driver then took the lease first, over that executing run's own (the
coordinator's direction: wait for each VM's executing run to finish under your lease), so that every
later run passed the VM over, and took the lock when that run let go of it - the run finished as it
would, restoring `CP-03`, and released only its own lease.

**What the rungs showed on each member** - `Install-DotnetSdk.ps1`, first with 10.0.404 and then with
11.0.100, then `-Verify` after the restart: 10.0.404 replaced 10.0.401 (rung 1 listed `10.0.404` and,
after the second install, `11.0.100`; `--list-runtimes` lists .NET 10.0.15 and 11.0.0, each of
`Microsoft.NETCore.App`, `Microsoft.AspNetCore.App` and `Microsoft.WindowsDesktop.App`, and no 10.0.12);
rung 2's probe ran as `10.0.15 x64` pinned to SDK 10.0.404, then as `11.0.0 x64` pinned to SDK 11.0.100;
rung 3 discovered 4,318 tests of the staged suite (`4d0aaf8`, still `net10.0-windows`) both times -
the second time built by SDK 11, offline, from 10.0.404's packs - and rung 4 ran 17 of 17. The zone
read `UTC` and `vmadmin`'s password `never` on every member.


**The two Outlook guests: new frozen checkpoints with SDK 11.** By
section 4.5's "Making a new frozen checkpoint", each under a lease, and as fast as it could be done,
because every second between the restore and the next checkpoint moves the frozen instant and the
indexed guest's frontier margin had 6 minutes 49 seconds left: the frozen checkpoint restored (time sync
off travels with it); the installer from a disc image attached to the running guest, not copied over
PowerShell Direct; `Install-DotnetSdk.ps1 -Execute -SkipVerify` (new: install, write the machine
environment, stop); the disc ejected; an ordinary running checkpoint. Then, the instant no longer at
stake, `-Verify` for `11.` and for `10.` on the guest that kept running - rungs 1 and 2, `SDK-ONLY` both
times, since every run's own staging proves the suite - and `Set-GuestClockFrozen.ps1 -FromCheckpoint
<ordinary> -NewCheckpoint <frozen> -Execute`. OUTLOOK.EXE never ran. SDK 10.0.404 is not on them:
`Testbed/MEDIA.md` says why, and why the live runner moves to them only with the code.

| Guest | From | Installer | Restore to ordinary checkpoint | Ordinary | New frozen | Frozen instant | Offset over 20 s | Proving restore |
| --- | --- | --- | --- | --- | --- | --- | --- | --- |
| `OutlookAI-Indexed` | `CP-22C-FROZEN-CLOCK`, 17:43:33Z | 3 min 35 s | 291.5 s | `CP-23C-SDK11` | `CP-24C-FROZEN-CLOCK` | **2026-10-03T17:48:32Z** (1791049712), 4 min 59 s after the old one | moved 1.7 s at most | 0.4 s before the instant |
| `OutlookAI-Unindexed` | `CP-16B-FROZEN-CLOCK`, 14:50:40Z | 3 min 44 s | 299.8 s | `CP-17B-SDK11` | `CP-18B-FROZEN-CLOCK` | **2026-10-03T14:55:50Z** (1791039350), 5 min 10 s after the old one | moved 1.1 s at most | 1.6 s before the instant |

Both verifies listed `10.0.401` and `11.0.100`, and rung 2's probe ran as `11.0.0 x64` by SDK 11.0.100
and as `10.0.12 x64` by SDK 10.0.401, each pinned. **What the new instants leave:** at the end of the
longest run a frozen record allows (its instant plus 90 minutes), the indexed hub's newest dated item
(17:25:22Z) is 113.2 minutes old, under the 115-minute frontier margin - 1.8 minutes to spare, where the
old instant left 6.8 - and the unindexed hub's about 109 minutes. `testbed.json`'s
`frozenClocks._dotnet11Next` recorded both until the commit that moved the code to .NET 11 made them
the guests' `frozenClocks` records - where `T1/FrozenGuestClockTests` proves them - and the live
runner's resting checkpoints. A frozen guest's clone cannot make its own (section 4.7), so the clones
are new copies of them, made the same day by `New-TestbedClone.ps1` (the coordinator's choice, Q-U2
(b)): `OutlookAI-Indexed3` from `CP-24C-FROZEN-CLOCK`, exported in 43 s and imported in 56 s once the
source's lease was free, and `OutlookAI-Unindexed3` from `CP-18B-FROZEN-CLOCK`, 26 s and 44 s. Each
was proven by a live run that named it, on the code moved to .NET 11: `20261118-083041-indexed-981f7cbbdde5`,
**PASS, 152 of 152**, and `20261118-083911-unindexed-0e5c4c2a18e0`, **PASS, 105 of 105** - both with no
artifact left, no census failure and no crash, the frozen-clock guard passing, the suite built on the
guest by SDK 11 from the run's own offline feed. `TestbedPool.ps1` lists them. `CP-22C-FROZEN-CLOCK`
and `CP-16B-FROZEN-CLOCK` stayed on the two sources, and `OutlookAI-Indexed2` and `OutlookAI-Unindexed2`,
copies of those, on the host, for the branches whose runner still named them, until all four were removed
on 2026-12-28 (section 2.11).

**The build machines' feed, once the code was on .NET 11.** The move took System.Data.OleDb,
Microsoft.Extensions.Hosting and System.Drawing.Common to 11.0.0, which the base checkpoint's feed
predates; the build runner stages a revision's missing packages for its run by itself (55 s in run
`20261118-081531-088f77d5612c`), so no checkpoint changed. That run found the runner's second attempt
blind to personal data: the first had moved the private list into the source tree, which the second
expands afresh. The runner now stages the list again before the second attempt.

**`OutlookAI-Exchange`: `CP-10-SDK11`.** Its runs carry its state forward, so the SDKs belong in a
checkpoint a run can restore. Under a lease, and by the coordinator's direction of 05:43: the first
attempt went into the state the runs had carried forward and was stopped part-way through the 10.0.404
install, before it had taken any checkpoint, because that state was stream E2's roaming-signature test
(four Office policy values removed, a test signature's roaming copy, and the test account's default
pointing at it); `CP-09-OFFICE-REARMED`, E2's checkpoint of 03:40 with Office re-armed and its policies
in place, was restored over it, which discarded that attempt too. On that state: the installers from a
disc image, copied in; `Install-DotnetSdk.ps1 -Execute -SkipVerify` for 10.0.404 (the installer 6 min
45 s, `INSTALLED`), then `-Execute` for 11.0.100 (8 min 13 s with its verify, `TEST-READY`: SDK 11
built the staged suite, 4,318 tests discovered, 17 of 17 run); no restart, Outlook not touched (it was
not running in `CP-09`); `CP-10-SDK11` taken running at 2026-11-18T05:01:38Z, a child of
`CP-09-OFFICE-REARMED`, and the VM saved. It is the newest checkpoint: the live runner's resting
checkpoint for this VM, the one a run that names `-Checkpoint` restores; a run that names none carries
the state forward as before.

**The mail server's own runtime (phase 3, 2026-11-18).** The installed server runs on a private copy of
Microsoft's .NET 11 runtime in `%LOCALAPPDATA%\OutlookAI\dotnet`, which setup's helper,
`OutlookAI.RuntimeSetup`, puts there on every install and every silent update (`McpServer/README.md`).
Three things measured on the way, on this workstation with SDK 11.0.100, each on a scratch app or a
scratch publish under `.work`:

| What | Finding |
| --- | --- |
| The apphost's search options | `AppHostDotNetSearch` `AppRelative;Global` with `AppHostRelativeDotNet` set: the app ran on the copy beside it although a machine-wide .NET 11 was installed, and on the machine-wide one once the copy was gone; `AppRelative` alone and no copy, and it refused to start. The SDK writes the options into the **published** apphost only - a build's own keeps the default search - so a developer build and the test suite are unaffected. |
| A referenced executable with those options | The server's publish **left out** `OutlookAI.ComHost.exe` (its publish apphost is made only when it is published itself); without the options the publish carries it. So only the server's apphost searches app-relative, and the server starts the COM host with `DOTNET_ROOT_X64` and `DOTNET_ROOT` naming its own runtime (`ComHostSupervisor.OwnRuntimeVariables`). |
| The real download | `PrivateRuntime.Run` - the helper's own .NET Framework 4.8 code - against a scratch runtime folder: Microsoft's zip downloaded, 39,856,058 bytes and the SHA-512 as pinned, 202 entries unpacked and swapped in, 3 s in all; run again, `already installed`, nothing fetched. Nothing machine-wide was written. |

The installer that carries the server and the helper, built by `Publish-AddInPayload.ps1 -WithServer`,
is 43.7 MB - under the updater's 50 MB - because the runtime is never inside it.

**The proof on a guest (phase 4, 2026-11-18): a fresh install and a silent update both end with a
working mail server on the private runtime, with no administrator rights and nothing machine-wide.**
On `OutlookAI-Unindexed2`, restored to `CP-16B-FROZEN-CLOCK` for each scenario and put back after - a
guest whose only machine-wide .NET is 10.0.12, so nothing but the private copy can start the .NET 11
server. The installer, built by `-WithServer` from `4978208`, and Microsoft's runtime zip beside it
under its own name, as the guest has no network (the coordinator's choice, Q-U3 (a)); the real
download was proven on the workstation instead (above). Every install and every check ran in session 1
as the logged-on user with a NOT elevated token (`Register-InteractiveTask.ps1 -RunLevel Limited`), so
an elevation prompt would have stalled it into its time limit; setup's own log says `User privileges:
None`, `Administrative install mode: No`. Driver and evidence: `.work\dotnet11\p4\runs\OutlookAI-Unindexed2-20261118-091257`
of the worktree `stream-u-dotnet11-runtime`.

| Scenario | Steps | What setup left | The server | The COM host |
| --- | --- | --- | --- | --- |
| **A, fresh** | the guest's OutlookAI uninstalled; the new installer `/SILENT` (23 s) | the helper took the zip beside the installer, checked 39,856,058 bytes and the SHA-512, unpacked 202 entries into `%LOCALAPPDATA%\OutlookAI\dotnet` (83.1 MB) and swapped it in, in 2.5 s; no work folder left; the machine-wide .NET unchanged; the add-in's own check, `OutlookAI.Core.AddIn.ServerDotnetRuntime` from the installed `OutlookAI.Core.dll`: complete, not machine-wide, available | answered `initialize` (protocol 2025-06-18) and `tools/list` (24 tools) over stdio and exited 0 when stdin closed; its host trace: `Using app-relative location [...\OutlookAI\dotnet] as runtime location` | started as the server starts it - `DOTNET_ROOT_X64` naming the private runtime, `--no-autostart`, no pipe - it loaded the private runtime and ran OutlookAI's code, which refused for want of a pipe (exit 2); **without** the variable its apphost found only the machine-wide 10.0.12 and refused to start (`0x80008096`) |
| **B, silent update** | the guest's OutlookAI uninstalled; the current release, **v3.1.0.325**, `/SILENT` (17 s, `DisplayVersion 3.1.0.325`); the new installer with the updater's own arguments, `/SILENT /SP- /NOCANCEL /NORESTART /NORESTARTAPPLICATIONS` (26 s) | the same as A: the zip, both checks, 202 entries, no work folder, the machine-wide .NET unchanged, the add-in's check available | the same as A | the same as A |

After A, the new installer's uninstaller removed the runtime folder and the helper's log, and left the
user's own `audit.log`, `scratch`, `signature-backups` and `tmp` in `%LOCALAPPDATA%\OutlookAI`.

**The interactive wizard waits on its Install button**, as it does for a user. The first attempt, at
08:34, ran it with nobody at the guest and killed it after 4 minutes, so the fresh install ran
`/SILENT`, as the updater runs it; `SetUpServerRuntime` runs the same on both paths, and only its
failure message differs. And `ConvertTo-Json` in Windows PowerShell 5.1 spent minutes of CPU on the
`PSPath` notes `Get-Content` puts on every line, which stalled the first attempt's scenario-B check;
the verdicts above come from the second attempt, at 09:12, which read files with `ReadAllLines`.

**The uninstaller as a user runs it (2026-11-18, the coordinator's follow-up).** Phase 4 uninstalled
from the PowerShell Direct session, elevated, because this section said that Inno's uninstaller,
started from the Limited scheduled task, never reached its second phase. The first attempt's own logs
do not bear that out: both of its uninstalls from that task removed the uninstall key, after 597 s and
130 s, for reasons not found, and the runs below took seconds. On `OutlookAI-Unindexed2` at
`CP-16B-FROZEN-CLOCK`, restored for each scenario, the checkpoint's own OutlookAI was uninstalled from
session 0 first; every other step ran through `Register-InteractiveTask.ps1 -RunLevel Limited`, the
logged-on user's session, not elevated, which is the live tests' route. Each uninstall ran the
uninstall key's `UninstallString` with only `/LOG` added, interactive, as Settings > Apps > Uninstall
runs it. The step answered the uninstaller's two message boxes as a user would: Yes to "Are you sure
you want to completely remove OutlookAI and all of its components?" and OK to "OutlookAI was
successfully removed from your computer.". It pressed them by the buttons' ids through Win32
messages, because UI Automation's managed client, from the task, saw no button in the first box.
Driver and evidence: `.work\dotnet11\p5\runs\OutlookAI-Unindexed2-20261118-122609` of the worktree
`stream-u-dotnet11-runtime`.

| Installed, then uninstalled | The two phases | What the uninstall took away | Machine-wide .NET |
| --- | --- | --- | --- |
| v3.1.0.325 | phase 1, `unins000.exe`, the step's child; phase 2, `%TEMP%\is-*-uninstall.tmp\_unins.tmp /SECONDPHASE=...`, phase 1's child, which wrote the log; 2.4 s from phase 1 appearing to phase 2 ending, both message boxes answered | all its install added but Inno's temp folder; and all of `HKCU\Software\OutlookAI`, the user's settings with it | unchanged |
| the build of `ecf1f35`, with the server | the same; 2.6 s | all its install added - the private runtime, 210 entries (`Deleting directory: ...\OutlookAI\dotnet`), and `dotnet-setup.log` among it - but Inno's temp folder and the testbed build's certificate; of `HKCU\Software\OutlookAI` only `InstallDir`, as Installer.iss has done since 3d0bc15 | unchanged: Microsoft.NETCore.App 10.0.12, 5,579 files, the same registry values |
| the same, `/VERYSILENT`, from a job that ended at once | phase 2 ran - its log spans 0.9 s | the same | unchanged |

Of what the old uninstaller removed, the new one leaves only the user's settings, which it keeps on
purpose. Two things stay after both, and neither is new. Inno's `is-*-uninstall.tmp` folder holds
the second phase's own copy, which cannot delete itself; Inno's next run clears it ("Cleaning up any
residual temporary files from previous Uninstall runs"). A testbed build also leaves its certificate
in the user's TrustedPublisher store: setup adds `{app}\OutlookAI.cer` there, and the uninstaller
deletes `OutlookAI` by name, which matches the release certificate (CN=OutlookAI, gone after the
v3.1.0.325 uninstall) and not the testbed's (CN=OutlookAI Testbed). A process that a Limited
interactive job starts outlives the job: `PING.EXE`, in the task's job, still ran 60 s after the job
had ended (`p5\runs\probe-task-end-20261118-123401`). So the second phase can be driven from a task.
Settings asks for its own confirmation and then starts the uninstaller from the shell, outside any
task's job; from there the uninstaller runs as it did here.

### 4.13 The load limit and the pause switch - every testbed VM, 2026-11-18 (Q195 (e))

**Why this section exists.** Section 4.7 ended on an open question: the pools kept memory free for the
maintainer and nothing kept processor time free, and with every member busy the host read 82 to 100 %
busy. He decided on 2026-11-18 (Q195 (e)): a new run starts only while the host's processors are below
about 70 % busy, measured over a sensible window, and otherwise waits and says so - the build-VM
runner, the live-tier runner and the start of a clone alike; and a pause switch he can flip when he
needs the PC, under which runs already going finish and no new one starts until it is flipped back.
`Testbed/host/TestbedLoad.ps1` is the gate every runner reads, `Testbed/host/Set-TestbedPause.ps1` the
switch, `Testbed/README.md` section 5b the contract. Raw logs: `.work\q-load\` of the worktree
`stream-q-testbed-load-limit`. **Since 2026-12-28 the limit is on work at normal priority or above
only** (question 268): the last part of this section.

**What "busy" is measured with, and why.** Measured on this host on 2026-11-18, with other agents'
runs and builds going, every reading over the same window:

| Window | GetSystemTimes | `\Processor(_Total)\% Processor Time` | `% Processor Utility` (Task Manager's) | Hypervisor logical processors, `% Total Run Time` | of which guest VPs / root VPs |
| --- | --- | --- | --- | --- | --- |
| 11.0 s | 62.0 % | 62.1 % | 81.3 % | 65.3 % | - |
| 10.0 s | 44.9 % | 44.8 % | 58.7 % | 46.9 % | - |
| 10.0 s | 46.3 % | 46.4 % | 59.0 % | 47.1 % | - |
| 11.1 s | 63.6 % | - | - | 64.9 % | 22.4 / 42.4 points |
| 10.1 s | 83.3 % | - | - | 85.3 % | 29.2 / 56.0 points |

`GetSystemTimes` - kernel32's idle, kernel and user time of every logical processor since boot - reads
what the `% Processor Time` counter reads, without a counter name in the machine's language (this one
was installed in Dutch). It includes the VMs because this host runs the hypervisor's ROOT scheduler
(the System log's Hyper-V-Hypervisor event 2: "Hypervisor scheduler type is 0x4", client Windows'
default), under which the guests' virtual processors run as the host's own threads: in the last row
the root partition's own virtual processors were busy 56.0 points of 85.3 and the guests' 29.2, and
`GetSystemTimes` read 83.3 - both together, less the hypervisor's own 2 points. Under the core
scheduler it would not see the VMs at all. `% Processor Utility`, which Task Manager shows, weighs
frequency boost in and read 13 to 19 points higher; the limit is on time busy, as the decision says.

**The window: 30 seconds.** Sampled every second for four minutes at about 60 % busy (37 looks, one every
5 s):

| Window | lowest | highest | mean | looks at or over 70 % |
| --- | --- | --- | --- | --- |
| 1 s | 36.4 % | 86.0 % | 60.2 % | 8 of 37 |
| 10 s | 40.0 % | 80.5 % | 60.8 % | 7 of 37 |
| 30 s | 47.5 % | 73.3 % | 62.3 % | 8 of 37 |
| 60 s | 48.5 % | 72.1 % | 63.5 % | 2 of 37 |

A 10-second look swings 40 points within a minute and would let a run in on any dip; a 60-second one
is the smoothest but costs every run a minute before it starts. Thirty seconds is the first look's
cost; a run that waits looks again on every turn of its wait, at the last 30 seconds of its own
readings, without waiting them out again.

**Runs that waited must not all start at once.** When the switch is turned off, or the load dips, every
run that waited sees the same reading in the same few seconds - and a new run's load shows only after
its VM has resumed and its build begun. So a run that takes a VM writes its start - the VM, and its
virtual processors' share of the host's, 12.5 % for a build VM and 18.75 % for an Outlook guest - and
every run counts the VMs others took in the last 120 seconds on top of what it measured. Reading those
starts, deciding and writing one's own is one step, under `Enter-TestbedLeaseClaim` on a name no VM has.
While the host is quiet this changes nothing: three build runs at 30 % count 30, 42.5 and 55 % and all
start, as before.

**In the queue (2026-11-18, once the polling cut of section 4.10 had landed).** The gate now sits
inside the testbed's queue. Every turn of a queued build run, and every turn of a live run's wait for a
guest, looks at the switch and the load first - before its place in the queue, any lease or any lock -
and a turn the gate holds back touches nothing but keeps the run's ticket, so the queue's order holds
when it opens. Once a member's lock or a guest's lease is had, the start is decided under the gate's
claim, as before. Between looks a run sleeps on the testbed's files - the switch's file, the starts,
the leases, the locks' owner files, the tickets - for at most 30 s, as a queued run does, where it
looked every 5 s; turning the switch off wakes every waiting run at once. The live run's wait before
its build and the clone maker's wait before its export sleep the same way.

**The proofs** - real runs of this branch, while about ten other agents' runs, on runners from before
the gate, kept every build VM and two guests busy and the host at 93 to 100 % (the gate's own reading
and `\Processor(_Total)\% Processor Time` alike):

| Proof | Run | Result |
| --- | --- | --- |
| A build run waits for the load, holding nothing | `20261118-033327-156063d5f0c0`, `Invoke-TestsOnBuildVm.ps1` at `827e160` | Its first look took 30 s; at 03:34:00 it printed `queued: the host's processors were 99 % busy over the last 30 s, not under the 70 % limit`, and once a minute after that `still waiting, since 03:34:00 (n min)`. No lease, no owner file and no `runs.log` line named it; `Set-TestbedPause.ps1` listed it with what it waited for and since when. Stopped at 03:42 to make room for the run on the final commit: it left only `Source.zip` and `request.json`, and the next status dropped its waiting record as the record of a process that had ended. |
| The pause switch holds back a waiting build run and a live run before its build | the run above, and `20261118-033611-indexed-156063d5f0c0`, `Invoke-LiveTierOnGuest.ps1 -Kind Indexed` at `827e160` | `Set-TestbedPause.ps1 -On -Reason 'stream Q proof'` at 03:35:57: the build run's next line read `still waiting, since 03:34:00 (2 min): the testbed is paused, since 2026-11-18 03:35 ('stream Q proof')`; the live run, started at 03:36:12, printed `waiting: the testbed is paused, ...` a second later and built nothing - its run directory held only `run.log` - and took no lease. `-Off` at 03:37: both went back to waiting for the load, 99 %. |

**The proofs in the queue** - real runs of this branch once the polling cut of section 4.10 was in it,
while other agents' runs, on runners without the gate, kept the three build VMs and two Outlook guests
busy and the host at 70 to 99 % (the gate's own readings):

| Proof | Run | Result |
| --- | --- | --- |
| A queued build run waits at the gate holding nothing, keeps its place, and starts once the load drops | `20261118-081540-450d0af33ff9`, `Invoke-TestsOnBuildVm.ps1` at `377c0e1` | Its first look took 30 s: `queued: the host's processors were 81 % busy over the last 30 s, not under the 70 % limit` at 08:16:16, then once a minute `still waiting, since 08:16:16 (n min)` at 70 to 89 %. At 08:20:54 the gate was open and the turn went on to the queue: `OutlookAI-Build is wanted first by run 20261118-080556-4850cdab3697, queued before this one`. While it waited its ticket stayed first among the build runs' - ahead of `20261118-082703-fcbe65d4c97a`, queued after it at 08:27 - and `Set-TestbedPause.ps1` listed it at 08:29: `since 08:16:16 (13 min), pid 113472 ... for the host's processors were 75 % busy over the last 30 s`. At 08:30:56: `gate: open - the pause switch is off, and the host's processors were 52 % busy over the last 52 s, under the 70 % limit - after 10 m 55 s at the gate`, and `VM: OutlookAI-Build2 is ours after 4 m 19 s in the queue`. Then the suite passed, 4513 of 4513, and the zone pass, 391 of 391; of its 43 self-tests one check failed, `Set-TestbedPause.ps1`'s that no start is written as `[]` - Windows PowerShell 5.1 writes `[`, two line breaks and `]` - and with the check reading it without white space every self-test passed in `20261118-084230-8a5dbdb8f31b`, 43 of 43, after `2 m 22 s` at the gate. 25 m 44 s in all: `gate 10 m 55 s`, `queue 4 m 19 s`. |
| A live run waits at the gate before its build, and looks again in its wait for a guest | `20261118-081544-indexed-450d0af33ff9`, `Invoke-LiveTierOnGuest.ps1 -Kind Indexed` at `377c0e1` | Before its build: `waiting: the host's processors were 81 % busy` at 08:16:15, once a minute after at 85 to 89 %, and `gate: open - ... 69 % busy over the last 30 s ... (3 m 19 s)` at 08:19:04. In its wait for a guest, after its own build: `gate: open - ... 63 % busy` at 08:20:55, the lease on the clone `OutlookAI-Indexed2` a second later, and its start in `gate\starts.json`: `OutlookAI-Indexed2`, 6 processors, 18.75 % of the host's. PASS, 2 of 2, 13 m 53 s in all, `gate 3 m 19 s` on its time line. |
| Two runs held for 12 and 13 minutes, then stopped when master moved | `20261118-080023-c822b3f4ac91` and `20261118-080241-indexed-c822b3f4ac91` at `32d1e10` | Both waited at 76 to 99 % from 08:01 and 08:03, the build run listed by `Set-TestbedPause.ps1` at 08:02 (`since 08:01:00 (1 min), pid 117576 ... for the host's processors were 96 % busy`); the live run's gate opened at 53 % at 08:14:41 (`11 m 59 s`), three seconds before both were stopped to merge master. Neither had taken a lease, a lock or a VM. |

**The processor budget (237 (a), decided on the maintainer's behalf 2026-11-30; in the gate since 2026-12-15).** The
load investigation of 2026-11-20 (`.work\vm-load-2026-11-20\` of the main checkout) found that on Windows 11
Hyper-V lets Windows schedule the VMs - the root scheduler, the only one Microsoft supports on client Windows -
and then Hyper-V's own processor caps and weights are not enforced: a 25 % cap changed nothing, 3.70 processors
used against 3.74 uncapped. Each VM's virtual processors run as threads that Windows moves between priority 15,
above every normal program thread (8), and priority 1, below all of them - under load about half their time at each
(the last part of this section) - and a user cannot lower them. So the gate bounds how much of the host the test VMs
hold together: at most half of the logical processors, 16 of this host's 32 (3/8, 12, until 2026-12-28), counted at
each VM's virtual processors - 4 for a build VM and the Exchange VM, 6 for an Outlook guest - on top of the 70 % rule.
In use is a testbed VM with a live lease, taken by hand or by a process that still runs; the sizes come from one narrow
Hyper-V query at the start (since 2026-12-15; one `Get-VM` a run before), the leases from their files, both read under
the gate's claim, so two runs never both fit on one reading. A VM may always start while no test VM is in use. Fewer virtual processors per VM, and the build VMs' own background work trimmed (237 (b), (c)),
wait for the next base rebuild or refreeze.

**The memory budget (236 (d), decided on the maintainer's behalf 2026-11-30, and how it counts
2026-12-15).** Until then a pool's second and third members started only while the
memory free at that moment covered their startup memory - 6 GB for a build VM, 12 GB for an Outlook guest -
plus 16 GB; the first members and the Exchange VM were never checked, and runs that looked at once all saw
the same free memory, so they could pile up. Now the gate's start step decides it for every VM, under its
claim: the host's available memory (kernel32's `GlobalMemoryStatusEx`) must cover the new VM's realistic
size, less what it holds already, and what the test VMs in use will still take as they grow to their own,
with 16 GB kept free. Realistic is what a VM holds once a run has it going: a build VM its static 6 GB, the
Exchange VM its static 8 GB, an Outlook guest about 6 GB of its dynamic memory - `OutlookAI-Indexed` resumed
at 2.5 GB on 2026-11-20; on 2026-12-15 `OutlookAI-Unindexed` held 3.9 to 4.7 GB in a short live run and
`OutlookAI-Indexed3` 5.0 GB in another. What the VMs hold now is one query of `Msvm_SummaryInformation` for
`Name, NumberOfProcessors, MemoryUsage`, about 16 ms where a `Get-VM` of the same VMs took 3 s, asked at a
start only; it gives the processor budget its sizes too. The leases' liveness check asks for its one process
by id since the same day (238 (b)): 0.4 ms a call under Windows PowerShell 5.1 where `Get-Process -Id` took
21 ms, and the gate asks it for every live lease at every start. Less memory for the VMs themselves (236
(a) to (c)) waits for the next base rebuild or refreeze.

**Only work at normal priority or above counts (question 268, decided by the maintainer 2026-12-28).** From
about 02:00 that night a program of another chat, 18 workers at below-normal priority, kept the host at 96 to
99 % busy, and no test run started: more than a dozen waited, the first since 00:51. Windows takes a processor away from
such work as soon as anything at normal priority wants one, so it does not slow the maintainer's own programs. The
limit is now on Windows' own counter `\Processor
Information(_Total)\% Priority Time`: the share of time the processors ran threads that are not low priority,
added up by the kernel as it runs them. `% Processor Time`, busy in all, is read beside it and stands in every
line about the load.

Where "low" ends, measured that night: one busy thread pinned to one processor of this host, 5 s for each
priority, with the host 74 to 100 % busy meanwhile.

| The busy thread | its priority | it got | that processor busy in all | `% Priority Time` there |
| --- | --- | --- | --- | --- |
| normal process, idle thread | 1 | 61 % | 100 % | 22 % |
| idle process | 4 | 66 % | 100 % | 27 % |
| below-normal process | 6 | 49 % | 100 % | 38 % |
| normal process, lowest thread | 6 | 48 % | 100 % | 32 % |
| normal process, below-normal thread | 7 | 81 % | 100 % | 16 % |
| below-normal process, above-normal thread | 7 | 87 % | 100 % | 11 % |
| **normal process** | **8** | 92 % | 100 % | **100 %** |
| below-normal process, highest thread | 8 | 95 % | 100 % | 100 % |
| above-normal process | 10 | 99 % | 100 % | 100 % |

What it read below 8 is what other programs did on that processor. So the line is between 7 and 8: a
below-normal or idle process does not count, a normal one does.

**Why not add up the processes instead.** Subtracting the low-priority processes' own times from the busy time
needs a list of all processes at both ends of the window, and loses every one that ended inside it: in 30 s
1,085 ended here, 1,067 of them low priority - the agents' short-lived shells and tools, Claude Code starting
all of its commands below normal - and 18 points of the host's 97 % belonged to no process on either list. At
that moment the subtraction read 69.9 %, where every run would have waited at 70. Looking ten times a second, some
minutes later, it found 43 points at low priority, 45 at normal and 3 of interrupts in a window in which
`% Priority Time` read 41 %. The list took 44 to 185 ms a look; the counter takes 2 to 6 ms.

**What it counts of a VM that works.** A third to a half, because Windows runs a busy virtual processor at low
priority for the rest. The 2026-11-20 investigation sampled the VMs' threads through a night of test runs: 52 % of
their time at priority 1 and 48 % at 15. In eight windows on 2026-12-28 `% Priority Time` showed about a third of
the VMs' work, and on `OutlookAI-Build3` with its four virtual processors busy Windows moved the threads between
the two levels all the time. At level 1 a VM gives way to any other program, also to one below normal: beside 32
busy below-normal threads such a VM did 3,098, 4,782 and 9,422 units of work a second in three measurements, against
8,600 to 9,900 without them; beside 32 idle-class threads it lost nothing. So this part is low-priority work like any
other, and the limit is right not to count it. The VMs are bounded by the processor budget, which counts every one
at its full size whatever it does.

**The budget in the order the runs came (2026-12-28).** Once the limit let the runs in again, from 03:50 on, the
three build VMs held all 12 processors of the budget, and whichever run looked first could take the 4 that one gave
back, while an Outlook guest needs 6: with build runs queued no such guest could start, and at 04:19 ten live runs
waited, the first since 04:01. So the start step now counts what the runs queued before it wait for
(`Select-TestbedFirstStarts` in `Testbed/host/TestbedLoad.ps1`): a later run waits while an earlier one that has a
free VM and the memory for it needs the processors. An earlier run whose VMs are all busy, or that the memory does
not hold, is passed over.

**A run passes one that waits only where that costs it nothing (2026-12-28, decided on the maintainer's behalf).**
That order alone let processors stand idle. At 17:25 the two indexed guests were at work, 12 of the 16, an unindexed
run was first in line for 6, and the ten build runs behind it, 4 each, could not start for as long as both guests went
on, up to an hour and a half. The root chat ended two waiting guest runs by hand to get the line going. Now a run that
finds one before it that cannot start yet goes when, with it at work too, that one still fits as soon as the first of
the VMs now at work is free (`Get-TestbedPassVerdict`): 12 - 6 + 4 + 6 = 16. The memory is asked the same way, where an
earlier run that the memory did not hold was passed over without a question until then.

**Half of the host for the test VMs, no longer three eighths (237 (a), 2026-12-28, decided on the maintainer's
behalf).** A release has three runs - the whole run on a build VM (4), a live run (6) and the rehearsal on a clean
machine (6) - which make exactly 16, so with 12 one of them always waited. The 12 had been chosen because a VM's virtual
processors run above every normal program. They do that for about half the time they work, so what counts is what a
normal program still gets. Measured that night on what ran anyway, the host 98 to 100 % busy: four busy threads
of normal priority for 6 s a round.

| Rounds | the work of all VMs on the PC meanwhile | each normal thread got | its longest stop |
| --- | --- | --- | --- |
| five, 05:29 to 05:30, two build runs going | 1.5 to 2.6 processors | 92 to 97 % of a processor | 3 to 30 ms |
| six, 05:38 to 05:39, a build run and a live run going | 1.6 to 6.0 processors, the PC's container VM in it | 92 to 97 % of a processor | 5 to 18 ms |
| seven, 05:45 to 05:47, the same two runs | 1.2 to 2.9 processors, all of it the two test VMs | 95 to 97 % of a processor | 5 to 13 ms |
| five, 07:00 to 07:02, two build runs and a live run going, 14 processors of the budget | 3.2 to 5.9 processors, all of it the three test VMs | 95 to 99 % of a processor | 8 to 16 ms |

What the threads got did not go down as the VMs did more: 97 % beside 3.3 processors' work, 94 % beside 6.0, 92 %
beside 2.0. On a full host a VM also gets far less than its size, since it gives way to low-priority work as well: one
with its four virtual processors kept busy got 1.5 to 2.5 processors that night. Not measured: four test VMs busy with
all their processors, and a program of the maintainer's that wants more than the 16 processors the budget leaves it -
there the VMs' share would show. His own limits stand beside the budget unchanged: the 70 % on work at normal priority
or above, and the pause switch. The share is one number, `$TestbedVmProcessorShare` in
`Testbed/host/TestbedLoad.ps1`.

**The live runs' builds are not held apart (2026-12-28).** A live run publishes its payload on the host before it
takes a guest, at below-normal priority like everything agents start, so the limit no longer spread those builds.
That night, with the host 90 to 100 % busy, each took, from its start to its last payload:

| Live runs building at once | each took |
| --- | --- |
| six, 03:51 to 04:05 | 8 to 11 minutes |
| four or five, from 04:11 | 5 to 6 minutes |
| about four, 05:05 to 05:12 | 3 to 5 minutes |
| one or two, 04:15 to 05:16 | 3 to 6.5 minutes |
| one, 05:24 to 05:35 | 10.5 minutes |

On quiet nights a build alone mostly takes 1 to 3 minutes. Against that figure one build at a time looked worth
having, and it was built that night and taken out again before it landed: the comparison that counts is with a build
alone on the same full host, and that one was no faster than one of four. One after another, six builds would have
kept the last run waiting for about half an hour, where all six together were done in 14 minutes. What makes a build
slow is the full host. A run on a build VM does not suffer from the builds either: its suite took 10 to 15 minutes that
night both with six builds beside it and with one or two.

**The testbed's own load at low priority (question 268, 2026-12-28).** The maintainer, the same night: *"run our
load as low prio as well where possible"*.

*On the host it already did, but for two things.* A rule of his own on this PC starts Claude Code and Codex below
normal priority, 6 where a normal program has 8, and what they start inherits it: the runners, git, `dotnet`,
MSBuild and its nodes, the guards, a release an agent starts. The idle-saver's scheduled task runs below normal too.
A look at the running processes that night found two of ours at 8: the C# compiler server `VBCSCompiler.exe`, which
Roslyn starts at normal priority whoever asks for it, and the build runner's janitor, which WMI starts at normal. So a
build of the server's projects outside Visual Studio now compiles in processes of its own, seen running at 6
(`UseSharedCompilation` in `McpServer/Directory.Build.props`), and the runner starts its janitor below normal
(`Start-DetachedProcess`). The price is time: the whole test project, built three times each way on the host 99 to
100 % busy, took 98, 71 and 73 s with the compiler server and 140, 120 and 116 s without it. The server had gone
before every other low-priority program, and it keeps the compiler and the analysers loaded.

*Below normal, and not lower.* `OutlookAI.Core` built at each priority, without the compiler server, on the host
85 to 100 % busy:

| Priority of the build | round 1 | round 2 | round 3 |
| --- | --- | --- | --- |
| normal | 27.6 s | 12.8 s | 11.9 s |
| below normal | 54.7 s | 20.5 s | 23.1 s |
| idle | 395.6 s | 31.3 s | 83.4 s |

At idle a build gets only what every below-normal program leaves, and agents and other low-priority work fill the PC
at below normal: once it took fourteen times as long as at normal. Windows' efficiency mode is no better. It is set
per process and a child does not inherit it, so every program of a build would need it, and one busy below-normal
thread in it did 1,718 units of work a second where a normal one did 2,512.

*A VM cannot be given a lower priority, and a busy one already gives way.* Under the root scheduler Hyper-V's caps and
weights are not enforced (above), so what is left is the VM's own two processes, `vmmem` and `vmwp`, which only an
administrator can open. Tried on `OutlookAI-Build2` with its four virtual processors busy, the host 100 % busy:

| `OutlookAI-Build2` | its work a second | three busy normal threads beside it, their work a second |
| --- | --- | --- |
| idle | - | 7,511 and 7,778 |
| busy | 9,385 and 9,910 | 7,542 and 7,682 |
| busy, both processes set below normal | 10,154 | 7,542 |

Windows accepted the class and it changed nothing: the virtual processors' threads went on moving between 1 and 15.
And there was nothing to win: the busy VM took nothing measurable from the normal program. So nothing is changed for
the VMs. Not measured: a VM's processes confined to some of the host's processors, the one lever left. It would take
an elevated task at every start of a VM, which was weighed for the processor budget on 2026-11-30 and not chosen
(question 237, option d). Not measured either: more busy normal threads than the 16 processors that the budget leaves
free of test VMs, where the half of the VMs' time at 15 would show.

### 4.14 Signature settings an administrator makes, set before Outlook starts - the Outlook guests, 2026-11-18 (Q200, Q201)

**Why this section exists.** OutlookAI follows an administrator's signature rules (Q156). A Group Policy or
Cloud Policy `NewSignature` / `ReplySignature` under `...\Common\MailSettings` was taken as every account's
forced default, and a default deployed in Outlook's own `Common\MailSettings` was ranked above an account's own
default, on the research's word (QUESTIONS.md, the Q147 decision log, item 5). Two questions were open: whether
Outlook lets one message use another signature, or none, under a forced default - until measured, OutlookAI
refused both - and where a deployed default ranks against an account's own. G2's first run (2026-11-17) could
not tell, because the value was written while Outlook ran and Outlook reads these settings when it starts; and
the live tier runs NOT elevated, where `HKCU\Software\Policies` is read-only. The maintainer decided on
2026-11-18 (Q200 (a), Q201): a runner step sets the setting as administrator before Outlook starts, the guest's
checkpoint undoes it, and a live test reads what Outlook inserts in a new mail, a reply and a forward. Raw
results: `.work\guest-live-runs\` of the worktree `stream-l-signature-followups`.

**How it runs, one call per scenario:**

    pwsh -File Testbed/host/Invoke-LiveTierOnGuest.ps1 -Kind Unindexed <commit> -SignatureSettings GroupPolicy
    pwsh -File Testbed/host/Invoke-LiveTierOnGuest.ps1 -Kind Unindexed <commit> -SignatureSettings Preference [-SignatureValueKind String]

From the guest's frozen checkpoint, after the frozen-clock guard and before Outlook starts, the runner runs
`Testbed/guest/Set-SignatureSettings.ps1 -Scenario <name> -ValueKind <kind> -Execute` in session 0 over
PowerShell Direct - elevated, Outlook closed. Through the shipped MCP server over stdio it makes the scenario's
test signatures (`manage_signature create`, each one's HTML its own name) and the hub account's own default
(`manage_signature set_default`), then writes the two registry values, REG_EXPAND_SZ unless `String` is
asked for, and says `SET`, or the run stops:

| Scenario | Registry values | The hub account's own defaults |
| --- | --- | --- |
| `GroupPolicy` (Q200) | `HKCU\Software\Policies\Microsoft\Office\16.0\Common\MailSettings`: `NewSignature` = `OutlookAI-McpTest-Q200-Forced-New`, `ReplySignature` = `OutlookAI-McpTest-Q200-Forced-Reply` | replies and forwards `OutlookAI-McpTest-Q200-Own-Reply`; none for new mail |
| `Preference` (Q201) | `HKCU\Software\Microsoft\Office\16.0\Common\MailSettings`: `NewSignature` = `OutlookAI-McpTest-Q201-Deployed-New`, `ReplySignature` = `OutlookAI-McpTest-Q201-Deployed-Reply` | new mail `OutlookAI-McpTest-Q201-Own-New`; none for replies |

So each run ranks the setting against the account's own default for one scope and shows, for the other, what the
setting does for an account with none of its own: the policy for new mail, the deployed setting for replies. (The
first policy runs gave the hub its own default for both, and then for new mail only.) Outlook then starts NOT
elevated on the tier profile, and the run is narrowed to
`T2/LiveSignatureSettingsTests.SetBeforeOutlookStarted_WhatOutlookInsertsInANewMailAReplyAndAForward_IsWhatOutlookAIInserts`,
told the scenario in `OUTLOOKAI_LIVE_SIGNATURE_SETTINGS`. The test checks that the step's state is what it
promised, sends one tagged mail to the hub for the reply and the forward, and opens three compose windows the way
Outlook's own New Email, Reply and Forward make them - an item added to the hub's Drafts with the hub account
sending, `Reply()` and `Forward()` on that mail - each with an inspector on the object the creator returned:
where Outlook inserts its default signature (section 4.6, item 6), and the shape that crashed Outlook on
2026-10-04, so crash dumps are armed at every run. From each it reads the `_MailAutoSig` region and the
document's text, the compose ribbon's Signature button (`SignatureInsertMenu`, `CommandBars.GetEnabledMso` and
`GetVisibleMso`) and Word's `EmailSignature` view, and closes the inspector discarding: nothing is saved. Then
OutlookAI's own drafts - `new_draft`, `reply_draft` and `forward_draft` with the signature left out, and
`new_draft` with another signature and with `"none"` - and the contract: OutlookAI inserts what Outlook inserts,
and allows another signature or none in one message exactly when Outlook's Signature button is open.

**The runs.** Each rested on its frozen checkpoint, the guest saved and its lease released; crash dumps were
armed in every one, and Outlook crashed in none. Every run that reached its test ended with the count tripwire's
post-run census at 0 failures; the test deletes its drafts and its seed mail in a finally, and the two that passed
counted no tagged item left.

| Run (`.work\guest-live-runs\`) | Guest | Setting, kind | The hub's own defaults | What came back |
| --- | --- | --- | --- | --- |
| `20261118-033717-unindexed-b66dcbd4f2f6` | `OutlookAI-Unindexed2` | Group Policy, REG_SZ | new mail and replies | reply and forward: the account's own reply default; the new mail not read - its editor answered NoWordEditor (0x80004005), the session's first compose window while Word was still loading (the reading asks ten times since). FAIL against the rule of then |
| `20261118-033720-indexed-b66dcbd4f2f6` | `OutlookAI-Indexed` | deployed, REG_SZ | new mail | INFRA: Outlook showed no main window within 10 minutes; other runs met the same on the indexed guests that day (the host under full load is one suspect) |
| `20261118-040336-unindexed-8859ce1d66a3` | `OutlookAI-Unindexed` | Group Policy, REG_EXPAND_SZ | new mail and replies | new mail, reply and forward: the account's own defaults. FAIL against the rule of then |
| `20261118-040340-indexed-8859ce1d66a3` | `OutlookAI-Indexed2` | Group Policy, REG_SZ | new mail and replies | BUILD: the guest's `dotnet --list-sdks` exited with no code at TEST-READY; not measured |
| `20261118-043844-indexed-678c23c56249` | `OutlookAI-Indexed` | Group Policy, REG_EXPAND_SZ | new mail | INFRA: Outlook's start showed nothing but `MsoSplash 'Opening - Outlook'` for 10 minutes - the first start with the window listing |
| `20261118-051741-unindexed-3d7655a42bb0` | `OutlookAI-Unindexed` | deployed, REG_EXPAND_SZ | new mail | new mail: the account's own default; reply and forward: NO signature. FAIL against the first follow-up, which used the setting where the account had none |
| `20261118-052836-unindexed-82b81858ee37` | `OutlookAI-Unindexed2` | Group Policy, REG_EXPAND_SZ | new mail | new mail: the account's own default; reply and forward: NO signature. FAIL likewise |
| `20261118-054317-unindexed-b96e49febb79` | `OutlookAI-Unindexed2` | Group Policy, REG_EXPAND_SZ | replies | new mail: NO signature; reply and forward: the account's own reply default. FAIL likewise |
| `20261118-054923-unindexed-f1e1d4264337` | `OutlookAI-Unindexed2` | deployed, REG_EXPAND_SZ | new mail | the same as `051741` - and OutlookAI, following the account's own default only, inserted the same: PASS |
| `20261118-055832-unindexed-f1e1d4264337` | `OutlookAI-Unindexed` | Group Policy, REG_EXPAND_SZ | replies | the same as `054317` - and OutlookAI the same: PASS |

**What Outlook does - Office LTSC 2024, 16.0.17932:**

1. **An account's own default is what goes in, whatever a policy or a deployed setting names.** A new mail, a
   reply and a forward got the account's own default under Group Policy (REG_SZ and REG_EXPAND_SZ) and under the
   deployed value (REG_EXPAND_SZ), in all seven runs that read a compose window with one.
2. **The setting is not used for an account with no default of its own either.** A reply and a forward of the hub
   with no reply default got no signature at all under the deployed `ReplySignature` and under Group Policy's;
   a new mail with no new-mail default got none under Group Policy's `NewSignature`. Not measured: a new mail
   with no default of its own under the deployed `NewSignature` - read as the other three. So on this Office
   these values do not decide what Outlook inserts. A Microsoft support engineer's test of 2023 (Microsoft Q&A,
   "Outlook 365: Signature forced by registry not working anymore") saw the same with an account's own default
   set - the value shown, greyed out, in the Signatures dialog and the account's own default in the new mail - and
   saw the value take effect where no default was set, which these runs did not. Writing the values as
   REG_EXPAND_SZ, as signature vendors tell administrators to, made no difference here.
3. **Outlook's Signature button stays open under a policy**, enabled and visible in every new mail, reply and
   forward of every run: one message may still get another signature from it, or none.
4. **Word's `EmailSignature` reported no default in any run, with or without a setting**, and listed every
   signature in the folder. It is no view of what Outlook inserts - the reason G1 to G3 could not read one.
5. **The first compose window of an Outlook session can refuse its editor for a moment** (NoWordEditor,
   0x80004005): the new mail of every run since the reading asks again took two attempts, a second apart; the
   reply and the forward one.

**What OutlookAI does since:** `SignaturePolicy.EffectiveDefault` - the one rule the draft tools,
`list_signatures` and `manage_signature` share - is the account's own default. A draft never gets a policy's or a
deployed signature as its default (`signatureSource` `policyDefault` is gone), `list_signatures` gives the
account's own as its effective defaults, another signature or `"none"` in one message is allowed under a policy,
and the policy itself is still read and listed. `DisableSignatures` was not measured and still means no
signature. Cloud Policy was not measured: the same values in a key of its own, treated as Group Policy. What
`manage_signature` refuses under a setting follows the dialog, below.

**The follow-up of the same day: a third scenario, a control, and Outlook's own Signatures dialog.** The
maintainer decided (Q156 (d), and the open case of finding 2): measure whether Outlook's own Signatures dialog
lets a user change the default, or delete the signature a setting names, and make OutlookAI follow; and measure
the deployed `NewSignature` for an account with no new-mail default of its own. The runner gained two scenarios -
`PreferenceNoOwnNew`, the deployed setting with the hub's own default for replies only, and `NoSetting`, the
control: the hub's own defaults for both scopes and no registry value - and `-SignatureDialog`, which opens
the dialog in the guest task before the suite and runs only the dialog's test
(`T2/LiveSignatureSettingsTests.SetBeforeOutlookStarted_TheSignaturesDialog_...`). `guest/Measure-SignatureDialog.ps1`
opens the dialog by Outlook's own command from a helper, waits up to 20 s for it to settle - its signature
list enabled or holding a signature - reads it through UI Automation, closes it with Escape, and reads the
signature folder's hashes and every profile's per-account defaults before and after.

| Run (`.work\guest-live-runs\`) | Guest | Scenario | What came back |
| --- | --- | --- | --- |
| `20261118-091020-unindexed-fbe6da9bd585` | `OutlookAI-Unindexed` | PreferenceNoOwnNew, what Outlook inserts | new mail: NO signature; reply and forward: the account's own reply default; OutlookAI the same - the insert test PASSED |
| `20261118-092318-unindexed-5b3f916ff672`, `092319`, `092929` | both | Group Policy, Preference, PreferenceNoOwnNew | the dialog read at once and closed with WM_CLOSE: every control of its signature tab disabled; the insert test that ran after it found the hub's own defaults no longer the step's |
| `20261118-095528-unindexed-b484d04c8b48` | `OutlookAI-Unindexed2` | Group Policy | the same, closed with Escape after 20 s that did not settle it - and the defaults changed all the same: the dialog's opening, not its close |
| `20261118-101838-unindexed-48f86f9628d1` | `OutlookAI-Unindexed2` | NoSetting | settled after 2.7 s: the signature list, New and the three boxes enabled, the boxes showing '(none)' for the account shown; nothing changed |
| `20261118-101955-unindexed-48f86f9628d1` | `OutlookAI-Unindexed` | Group Policy | did not settle in 20 s: the list, New, Delete, Save, Rename and the three boxes disabled, the boxes empty; on opening, both accounts' own defaults became the policy's - the hub's reply default from its own to the policy's and a new-mail one added, the identity account's new-mail default from its own to the policy's and a reply one added |
| `20261118-102112-unindexed-48f86f9628d1` | `OutlookAI-Unindexed` | Preference | the same as Group Policy, with the deployed values |
| `20261118-102229-unindexed-48f86f9628d1` | `OutlookAI-Unindexed2` | PreferenceNoOwnNew | the same |

6. **Under Group Policy and under the deployed setting alike, Outlook's Signatures dialog lets a user do nothing
   with signatures.** It shuts its default choice - the account, New messages and Replies/forwards boxes - its
   signature list and its New, Delete, Save and Rename buttons, and stays so for 20 s. Without a setting it opens
   all of them within 3 s. So a user can change no default and delete no signature there, the setting's or another.
7. **Opening that dialog under either setting rewrites every account's own defaults to the setting's**, with
   nothing pressed and the dialog closed with Escape - both accounts of the tier profile, both scopes, in all four
   runs with a setting; none in the control. From then on an account's own default is the setting's, so finding 1
   holds only until somebody opens the dialog - and a probe that opens it before the insert test changes what
   that test measures: the two run apart since.
8. **The deployed `NewSignature` is not used for an account with no new-mail default of its own either** - finding
   2's open case, measured: the four combinations of setting and scope now all say the same.
9. **The dialog's signature list shows no items to UI Automation**, enabled or not, so no program can select one
   signature there: the reading is the list's own state.

**What OutlookAI does since the follow-up:** `manage_signature` refuses a change of an account's default, and
deleting the signature the setting names, under a policy and under a deployed setting alike
(`SignaturePolicy.TakesDefault` and `LocksSignature` then), where until then a deployed setting left both open. A
draft's default stays the account's own, read each time - after the dialog's rewrite that is the setting's, as in
Outlook. The dialog also shuts creating, editing, renaming and deleting every other signature under a setting,
which `manage_signature` still allowed until Q228 (b), below.

**What OutlookAI does since Q228 (b):** while a policy or a deployed setting names a default signature,
`manage_signature` refuses every write - `create`, `update`, `delete`, `set_default` and `clear_default`, for the
setting's signature or any other and for either scope - with the reason `default_set_by_policy`, before anything is
written (`signature_forced_by_policy` is gone). One rule decides it, `SignaturePolicy.LocksSignatures`, and the
refusal, `list_signatures`' `defaultsLocked` and the dialog test ask it; the dialog test's contract is now that the
dialog's New messages and Replies/forwards boxes, its signature list and its New button are shut exactly when
OutlookAI refuses every write. Every setting measured here named both scopes, so a setting that names one scope
alone was not measured, and is treated as shutting the dialog the same way. A value that is empty, blank or not a
string names nothing (T1 pins it), so it locks nothing. One message's signature stays free under a setting, as
Outlook's Signature button left it (finding 3, Q231): the draft tools, and the add-in's own choice after its task
pane wrote the body, may put another signature in, or none.

**The runs of 2026-12-15**, at `27ba2f8a` of the worktree `stream-l-signature-choice`, one at a time. The
change also took the add-in's own choice off the opening of a compose window (Q225, Q226, Q231), so the two
runs with the add-in drove the pane. Each guest rested on its frozen checkpoint, saved, its lease released;
crash dumps were armed in every run and Outlook crashed in none; every count-tripwire census found 0
failures. The runner's artifact sweep was in none of these selections, so their summaries say NOT PROVEN for
artifacts. Nothing here opened an unsaved reply or forward on screen, the one case the removed opening choice
acted on: that removal rests on T1 `TaskPaneSignatureChoiceTests`, which reads the pane's source, and on the
add-in built from it.

| Run (`.work\build-vm-runs\`, `.work\guest-live-runs\`) | Machine | What ran | What came back |
| --- | --- | --- | --- |
| `20261215-141747-98c1d8aceda0` | `OutlookAI-Build2` | the non-live suite, the zone pass and every self-test | PASS: 5003 of 5003, 391 of 391, 47 of 47 |
| `20261215-142919-unindexed-98c1d8aceda0` | `OutlookAI-Unindexed` | `-WithAddIn`, the 22 live tests whose names hold `LivePaneTests` or `Signature` | PASS, 22 of 22 (21 in T2 and the T3 manage_signature cycle over stdio). G2 had create, update, delete and the other scope's default refused with the deployed default written, both test signatures unchanged. The pane asked nothing before its button was clicked, then replaced the agent's signature with its AI's choice and added its choice to a draft made with `"none"`, the picture embedded each time (0 of 1 linked); both drafts were saved ones, which the opening choice of before left alone too. `update_draft` added a signature to a reply that had none, between the text and the quote |
| `20261215-144232-indexed-98c1d8aceda0` | `OutlookAI-Indexed` | the same | PASS, 22 of 22, the same lines |
| `20261215-145525-unindexed-98c1d8aceda0` | `OutlookAI-Unindexed3` | Group Policy, `-SignatureDialog` | PASS: the account, New messages and Replies/forwards boxes, the signature list, New and Delete disabled, the boxes empty, and OutlookAI refuses every write; opening the dialog rewrote both accounts' own defaults to the policy's, as finding 7 says |
| `20261215-150611-unindexed-98c1d8aceda0` | `OutlookAI-Unindexed` | NoSetting, `-SignatureDialog` | PASS: settled after 2.2 s, the three boxes, the list and New enabled, the boxes showing '(none)', and OutlookAI refuses no write for a setting; no default changed |

### 4.15 The Outlook crashes that left no dump - `OutlookAI-Indexed`, `OutlookAI-Unindexed` and `OutlookAI-Indexed2`, 2026-11-18 (stream K2)

**Why this section exists.** OUTLOOK.EXE crashed twice that day with crash dumps armed, and neither crash left
one: an access violation in `mso40uiwin32client.dll` at offset `0x11d8c7` in stream U's run
`20261118-095132-unindexed-aa7f226fc8be` (`OutlookAI-Unindexed`, `CP-18B-FROZEN-CLOCK`, a forward drafted with a
signature), and at `0x11da7e` in stream K2's `20261118-121556-indexed-65d391fef8df` (`OutlookAI-Indexed`,
`CP-24C-FROZEN-CLOCK`, a reply drafted in the typed-text test of the Q149 measurement). Each run's arming said
`VERDICT: ARMED`, each run's listing found no dump and no `WerFault.exe` still running, and each Application log
held the crash's event 1000. Every earlier Outlook crash under the arming left its full dump: 32 in `OLMAPI32.DLL`
(4.6) and 5 in `OUTLOOK.EXE` itself (4.11).

**What was measured**, on `OutlookAI-Indexed2` (`CP-22C-FROZEN-CLOCK`, the same Office 16.0.17932.20996 and
Windows 10.0.26200), restored to its checkpoint after each step, with throwaway programs only - never Outlook:

* The arming is what the run thinks it is. After `Set-OutlookCrashDumps.ps1 -Execute` the `LocalDumps` keys of
  `OUTLOOK.EXE`, `WINWORD.EXE` and the probe each hold `DumpFolder` (REG_EXPAND_SZ) `C:\OutlookAI-Q5\crash-dumps`,
  `DumpType` 2 and `DumpCount` 10; the folder grants Authenticated Users Modify; no `Disabled` value or policy is
  set; `WerSvc` starts on demand; `AeDebug` names no debugger, so nothing displaces the local dump; and C: has 84.5
  GB free. `-Prove` left a full dump of 29.9 MB.
* Every way of reporting a crash that writes event 1000 also wrote the local dump: a copy of `rundll32.exe` crashed
  on `DebugBreak`; a program that let an access violation go unhandled (93 MB); one that caught it and handed it to
  `faultrep.dll`'s `ReportFault` (92 MB).
* A program that files its crash through WER's own calls - `WerReportCreate` (critical, or application crash),
  `WerReportAddDump` with the exception, `WerReportSubmit` queued and out of process - wrote event 1001 and NO local
  dump, as Microsoft's page on local dumps says of programs that do their own crash reporting. It wrote no event
  1000 either.
* WER keeps no dump with any report on these guests: every report folder held `Report.wer` alone, the crash's own and
  the self-filed one, even with the dump asked for and `ChangeDumpTypeByTelemetryLevel` set to 0. Telemetry is at
  `AllowTelemetry` 1.
* No event channel records whether a local dump was written: `Microsoft-Windows-WER-Diag/Operational` and the other
  WER channels stayed empty over a crash.

**What it means.** Both crashes wrote event 1000, so neither was a crash Office reported itself: each took Windows'
own crash path, on which the local dump was written every time it was measured, and lost the dump somewhere along
it. Where is not known, because what WER recorded about the two crashes - event 1001 and its report folder - went
with the guests' restores.

**What a run keeps now.** `Invoke-LiveTierOnGuest.ps1` records each OUTLOOK.EXE crash's event 1001 whole, in
`guest\crash-events.log`, and counts the reports those events name (WER logs 1001 more than once for one report:
twice for one crash, measured); and it copies the files of every WER report folder of an OUTLOOK.EXE crash written
during the run - the machine's queue and archive, and each user's - into `wer\<guest>\`, named after the folder,
whether or not a dump was written. Proved on `OutlookAI-Indexed2` with the runner's own two steps, evaluated from
its source, after a program named `OUTLOOK.EXE` - a copy of `rundll32.exe`, not Outlook - crashed there: `CRASHES 1`,
`WER-REPORTS` and both events 1001, the local dump listed, and the report's `Report.wer` copied beside it. The next
such crash will say which report WER filed, of what kind and with what status; whether it leaves a dump is not
settled by this.

**The hunt** (the coordinator's decision of 2026-11-18). `Invoke-LiveTierOnGuest.ps1 -HuntFirstChance` is the one
run that leaves a dump of this crash for certain: `guest/Watch-OutlookFirstChance.ps1`, Windows' own debugging API
through `Add-Type`, is attached to every OUTLOOK.EXE of the suite's session as it appears and writes one full
dump at the first first-chance access violation in `mso40uiwin32client.dll` - before Outlook's, Office's or
WER's handlers run - and one at any second-chance exception, then passes the exception back to Outlook. The
suite repeats the tests the two crashes struck in, each leg in a dotnet test of its own: the Q149 typed-text
tests (`LiveQ149TypedTextTests`, K2's crash was in its reply), and stream U's - the crash struck inside
`LiveSignatureTests.ReplyDraft_WithSignature_InsertsAboveQuote_ThenUpdateSwapsItForAnother_ThenNoneRemovesIt`
(17:07:35 to 17:08:00 by its TRX, the crash at 17:07:41.9), and
`LiveDraftOptionsTests.ForwardDraft_CcBccAppend_AndSubjectOverrideKeepsTheForwardedContent`, which its summary
named first, failed after it. Both crashes were the product's reply drafted with a signature in a windowed
Outlook. Off by default and refused on the Exchange VM: a debugger changes what it is attached to, and a
full dump holds the mailbox.

**The first catch** - run `20261118-150312-indexed-3577d9a3f9fd` on `OutlookAI-Indexed` (`CP-24C-FROZEN-CLOCK`), in
round 11 of 20, after ten rounds that passed. Outlook pid 5464 had been up 15.7 minutes, the same process through
every round, when the debugger wrote `OUTLOOK.EXE.5464.firstchance.dmp` at the first-chance access violation, and
`OUTLOOK.EXE.5464.secondchance.dmp` at the second chance; WER then wrote `OUTLOOK.EXE.5464.dmp` itself. All three,
about 1.1 GB each, are kept whole in the run's `dumps\OutlookAI-Indexed\` with their reports, WER's report in its
`wer\OutlookAI-Indexed\`, the debugger's log in its `results\OutlookAI-Indexed\first-chance.log`.

* **The fault.** `mso40uiwin32client.dll+0x11DA7E`, in the function at `+0x11D910`: `lock inc dword ptr [rbx+8]`
  (`F0 FF 43 08`) with `rbx` 0x40000, so a reference-count increment on an object pointer that is not one, WRITING
  0x40008. The same offset as K2's crash of that morning; stream U's, at `+0x11D8C7`, lies just before this function.
* **The stack**, from the bottom: Outlook's main thread; its message loop dispatching an incoming COM call -
  `combase`, `rpcrt4!NdrStubCall2`, `oleaut32` - into Outlook's `IDispatch::Invoke` (`OUTLOOK.EXE+0x207C60`, the
  slot 4.6 found), whose arguments on the stack read `wFlags` 3 and no argument; some fifteen Outlook frames; Word
  (`WWLIB.DLL`) calling `SetWindowPos`; the kernel delivering the message that causes synchronously
  (`ntdll!KiUserCallbackDispatcher`), through Office's window subclasses (`mso98win32client`, `mso20win32client`,
  `comctl32`), into Word's window procedure (`WWLIB.DLL+0x256DC0`), which called `mso.dll` (`+0x1E9910`), which
  called `mso40uiwin32client`.
* **The call in flight.** The test was in `LiveQ149TypedTextTests.Q211_WhatOutlooksOwnComposeWindowMakesOfTypedText`,
  at the product's forward of its source mail (`MailService.ForwardDraft`, `CreateDerived`), which failed with
  `0x800706BE` "before Outlook was given anything to save": the derived draft's first call, `Forward()` on the source
  item, a method with no argument, as the `Invoke` frame reads. Just before it the test had shown Outlook's own forward
  window for the same mail, typed into it and closed it with `Close(olDiscard)`. Stream U's crash came six seconds into
  `ReplyDraft_WithSignature_InsertsAboveQuote_ThenUpdateSwapsItForAnother_ThenNoneRemovesIt`, after product drafts
  only; K2's earlier one at the product's reply in the same typed-text test.
* **What it is not.** Not OutlookAI's use of Word's editor: `WordEditor` is not on the stack, and the draft had not
  reached it. Not the timing after a fast restart: that Outlook had run 15.7 minutes and served ten rounds. It is
  Office's own code - Word's window procedure handing a window message to `mso40uiwin32client`, whose object is bad -
  reached while Outlook served the product's derived-draft call.
* **Why the two crashes before left no dump** (inferred from three crashes' codes, events and dumps, not from Windows'
  source). The access violation happens inside a kernel-to-user callback. Under the debugger it went to the debugger
  first, then left the callback as `0xC000041D`, STATUS_FATAL_USER_CALLBACK_EXCEPTION, non-continuable, which took the
  ordinary unhandled path: event 1000 read `0xc000041d`, and WER wrote its local dump. The two crashes without a
  debugger wrote event 1000 with `0xc0000005` and no dump: Windows reported them from the callback itself, a path on
  which no local dump was written.

**The second hunt and the crashes beside it.** Run `20261118-153836-indexed-3c8d7619885c` (the same guest and
checkpoint) caught a crash of the same component in another module, in round 10: an access violation WRITING freed
memory at `dcomp.dll+0x26B0B` (DirectComposition), on a thread `mso40uiwin32client.dll` started itself
(`+0x1A6140`), whose stack is `mso40uiwin32client` calling into `dcomp` - not in a window callback, so it stayed
`0xC0000005` at the second chance and WER wrote its local dump of it, as it did of every earlier Outlook crash.
Outlook's main thread was then in Outlook code called from `FM20.DLL` (Forms 2.0), and the product was at its reply
with a signature in the typed-text test, past its save ("a draft may have been saved"). Two runs of stream R1 and U
on `OutlookAI-Unindexed` (`CP-18B-FROZEN-CLOCK`), `20261118-152310-unindexed-d4637b195672` and
`20261118-095132-unindexed-aa7f226fc8be`, crashed at `mso40uiwin32client.dll+0x11D8C7`, just before the function of
the first catch, each six seconds or so into
`LiveSignatureTests.ReplyDraft_WithSignature_InsertsAboveQuote_ThenUpdateSwapsItForAnother_ThenNoneRemovesIt`, with
event 1000 reading `0xc0000005` and no local dump. R1's run kept WER's report: `IsFatal` -1 where the hunt's report of
the first catch reads 1 - WER filed the crash that left no dump as one it did not count fatal, which fits the reading
above. So five crashes: every one in `mso40uiwin32client.dll` or below it, every one while the product was creating
a reply or a forward in an Outlook with its window, at its first call (`Forward()`) or after its save, with a
signature or without; none in a new draft, which the same tests make as often.

**The third catch, on an unindexed guest** - run `20261118-160758-unindexed-547718b16c6f` on `OutlookAI-Unindexed3`
(`CP-18B-FROZEN-CLOCK`), in round 4. Its first-chance access violation is at `mso40uiwin32client.dll+0x11D8C7`, the
offset of U's and R1's crashes, and it is the first catch's instruction, `lock inc dword ptr [rbx+8]` with `rbx`
0x40000, in the function before it (`+0x11D74C`): two places that increment one reference count through one bad
pointer. The incoming COM call under it reads `wFlags` 3 and one argument, the string "Message" - the product's
`ModifiedFormPages.Add("Message")` on its reopened reply, after the save ("a draft may have been saved"), the step the
editor route of Q208 B takes in an Outlook with its window. Beneath it: Word (`WWLIB.DLL`), Office's
`mso98win32client.dll` and `mso.dll`, and `mso40uiwin32client` destroying a window (`NtUserDestroyWindow`), whose
kernel callback re-entered `mso40uiwin32client`'s own window procedure; that walked its tree of UI elements ten levels
deep to the bad one. Like the first catch it left the callback as `0xC000041D`, and WER wrote its dump.

**What the five have in common.** The fault is in Office: one bad pointer, 0x40000, among `mso40uiwin32client`'s UI
elements, met wherever Word makes that UI lay out a window, tear one down or compose it (the `dcomp.dll` crash).
Every crash came while the product was making a reply or a forward in an Outlook with its window, and the call in
flight differed: the creator itself (`Forward()`, before anything was saved) in one, the form page
(`ModifiedFormPages.Add("Message")`, and Forms 2.0 on the main thread in the `dcomp.dll` one) in two, after the save.
The new drafts the same tests make, as many and by the same route, never crashed.

What OutlookAI does about it, if anything, is the maintainer's decision.

**The variants** (the coordinator's direction of 2026-11-18, option (b)): which part of a reply or a forward the
crash needs. `Invoke-LiveTierOnGuest.ps1 -HuntFirstChance -HuntVariant <variant>` runs, instead of the legs above,
one leg a round of `T2/LiveHuntDerivedDraftTests`, for `-HuntLegMinutes` each: a reply and a forward by turns
from one mail the leg sends the hub itself, each deleted by its EntryID as soon as it is made, one attempt line a
draft (cell `S5-hunt-<variant>`) and a summary line a leg - so a run counts the derived drafts that came before a
crash. ProductLoop is the control: the product's `reply_draft` and `forward_draft`, display off, in the runner's
windowed Outlook, its main window as Outlook opened it on the Inbox. Each other variant changes one thing:

| Variant | What it changes |
| --- | --- |
| OtherFolder | the main window is moved to the Calendar before the first draft, so no mail is on screen |
| NoWindow | the windowed Outlook is ended once the source has arrived, and the drafts are made in one COM starts, with no window (the product promotes its first draft, and reads the rest directly) |
| NoFormPage | the drafts are made through the object model the product's direct way - Reply() or Forward() saved, re-opened by EntryID, the editor read, a line put above the quote, `Close(olSave)` - without `ModifiedFormPages.Add("Message")` |
| BareCreators | only `Reply()` or `Forward()` on the source, the result released unsaved: nothing is written |
| ColdStarts | Outlook ended through the shared graceful stop (`LiveComposeProbe.StopOutlook`, rule 7) and started with no window by a COM client, up to `HuntPlan.MostColdStarts` (100) times a leg; in each the product's reply, which it promotes as that process's first draft (Q208 B), and then its forward, the derived draft after a promotion. Every start records the guest's time and says when its clock jumped |

`-HuntVariant LegsOtherFolder` runs the legs above instead, each round after a step of the same test,
`CalendarOnly`, that moves the main window to the Calendar and makes nothing.

Only the hunt's suite script sets the variables that name a variant, its leg minutes and whether a window is shown
before each draft (`T2/HuntPlan.cs`), so the loop writes a NOT RUN line and makes nothing in any other run. With
`-HuntShowEach`, every draft of the loop comes after a compose window shown and closed: a reply or forward the object
model makes and saves, opened in an inspector and promoted the product's own way - parked off screen, activated,
hidden, as the typed-text tests read every draft - then closed discarding and deleted; with `-HuntTypeEach` as well,
that window is displayed on screen and two lines are typed at Outlook's insertion point through Word's own typing, as
the typed-text tests do, before it is closed discarding. Without either a loop shows no window at all.
With `-HuntPromoteAfter` each draft a loop saves - the product's, or NoFormPage's - is re-opened by its EntryID as soon
as it is made, promoted the product's own way and closed discarding, as the typed-text tests read every draft of
theirs. With
`-HuntReleaseAfterClose` the typed window keeps its Word document until the window is closed and releases it after,
as the typed-text tests' window does (`TypeIntoTheComposeWindow`) and as the product's own compose does
(`ReviseHeldDocument`); without it the loop releases the document first and closes the window after, as the
product's promotion read does (`Q149Editor.ReadLookOf`). With `-HuntDisplayEach` the product makes each of its drafts
with display on - the draft tools' default, which opens the draft in a compose window for the person to review - and
the loop closes that window, discarding nothing the product saved, before the next draft.

Every hunting run also writes Office's Click-to-Run build, channel and update setting and the hunted module's file -
its path, size, time and SHA-256 - to its console as `HUNT-OFFICE` lines, which the summary reads back. The
summary's hunt line also counts the .NET exceptions every Outlook of the run threw, from the debugger's log
(0xE0434352, `Get-HuntClrExceptionCount`): on these guests only OutlookAI's add-in runs .NET code inside Outlook, so
a ribbon callback that fails again shows there.

**OutlookAI's own add-in loads in every Outlook of these runs, and the crash does not need it.** Every Outlook
guest's frozen checkpoint holds it installed and loading (`LoadBehavior` 3), and the first catch's dump has the .NET
runtime it needs, `clr.dll`, in OUTLOOK.EXE, with 653 .NET exceptions thrown inside Outlook in the debugger's count.
Inside Outlook the add-in hooks every new inspector and, when one is activated or, since 2026-12-31, found on the
screen (section 4.25) - every compose window the
typed-text tests display - adds its "AI Assistant" task pane to it, which Office's own UI code hosts; it removes the
pane when the inspector closes. So `-HuntWithoutAddIn` (`-WithoutAddIn` since 2026-12-21, for any run on an Outlook guest;
the old name still works) turns it off for a hunting run: `LoadBehavior` 0, written in
the session Outlook runs in before the Outlook the suite is handed starts, and the restore at REST brings the
checkpoint's value back. Each round writes a `HUNT-OUTLOOK` line per OUTLOOK.EXE saying whether it holds `clr.dll`.
Run `20261118-172844-unindexed-f62b99283e2c` (`OutlookAI-Unindexed`, `CP-18B-FROZEN-CLOCK`) turned it off -
`ADDIN-OFF 0 (was 3)` - and no OUTLOOK.EXE of any round held `clr.dll`; the Outlook that crashed threw no .NET
exception at all. In round 18 the product's forward in the typed-text test, right after the test's own typed forward,
met the first catch's fault: an access violation writing 0x40008 at `mso40uiwin32client.dll+0x11DA7E`, the same
stack, which left the kernel's callback as 0xC000041D. Its first- and second-chance dumps and WER's are in the run.

**How many derived drafts came before each crash** - every hunt that crashed, counted from its TRX files up to the
call the crash struck: the typed-text tests' attempt lines, and the reply and forward tests by what each makes.

| Run | Add-in | Round | The product's, the object model's | The call that crashed |
| --- | --- | --- | --- | --- |
| `20261118-150312-indexed-3577d9a3f9fd` | on | 11 | 156, 64 | the product's forward |
| `20261118-153836-indexed-3c8d7619885c` | on | 10 | 136, 55 | the product's reply with a signature |
| `20261118-160758-unindexed-547718b16c6f` | on | 4 | 46, 19 | the product's reply with a signature |
| `20261118-172844-unindexed-f62b99283e2c` | off | 18 | 265, 108 | the product's forward |

That is 603 of the product's replies and forwards and 246 of the object model's for four crashes: one crash in
about 150 of the product's, or about 210 of all of them. Every one of them was made right after a compose window was
displayed, typed into and discarded, or opened to read its layout and closed.

**The loops did not crash.** The same Office, the add-in loaded, a debugger on every Outlook:

| Run | Guest | Variant | Made, and no crash |
| --- | --- | --- | --- |
| `20261118-171541-unindexed-d9dd3c457f1e` | Unindexed3 | ProductLoop | 2,916 of the product's replies and forwards |
| `20261118-171625-unindexed-d9dd3c457f1e` | Unindexed | OtherFolder | 3,108 of the product's, the main window on the Calendar |
| `20261118-171603-indexed-d9dd3c457f1e` | Indexed | NoFormPage | 6,478 by the direct route without the form page |
| `20261118-171647-indexed-d9dd3c457f1e` | Indexed3 | BareCreators | 15,936 calls of Reply() or Forward() |
| `20261118-174218-indexed-21c2482d1e85` | Indexed3 | ProductLoop, a window shown before each | 1,704 of the product's, each after one |
| `20261118-174257-unindexed-21c2482d1e85` | Unindexed3 | NoFormPage, a window shown before each | 2,231, each after one |
| `20261118-174324-indexed-21c2482d1e85` | Indexed | BareCreators, a window shown before each | 3,874, each after one |

The product's own replies and forwards with no compose window shown around them - the way an agent drafts through
the MCP server - did not crash once in 6,024, with the main window on the Inbox or on the Calendar. Nor did the object
model's direct route without the form page, in 6,478, nor Outlook's creator alone, in 15,936. A window shown and
closed before each draft - a reply or forward promoted the product's own way, parked, activated and hidden, 7,809 of
them, each of which the add-in put its task pane on (3,411 .NET exceptions in one such Outlook) - did not make it
crash either. On loops that never crash, the variants cannot say which part of a reply or a forward the crash needs.
What they do say is that it needs something the typed-text tests do and the loops do not.

**The main window on the Calendar did not stop it.** `-HuntVariant LegsOtherFolder` ran the legs above with the
main window moved to the Calendar before every round (its step's line reads `folder 'Calendar', item type 1, 0
selected`). Run `20261118-183841-unindexed-1126c8381217` (`OutlookAI-Unindexed3`) went 20 rounds in its 30 minutes
without a crash - 300 of the product's derived drafts and 120 of the object model's. Run
`20261118-192835-unindexed-05575ea62dde` (`OutlookAI-Unindexed`) crashed in its first round, 16 seconds into the first of the
typed-text tests: the product's forward, the fifth derived draft of a fresh Outlook, after two of the product's
replies and the test's own typed reply and forward, met the same fault at `+0x11DA7E`, writing 0x40008. With those
two, six hunts of the crashing tests crashed five times in 905 of the product's derived drafts and 368 of the object
model's: one in about 180 of the product's.

**Nor did a typed window before each draft.** Run `20261118-184723-indexed-05575ea62dde` (`OutlookAI-Indexed`, 30
minutes, `-HuntShowEach -HuntTypeEach`): before each of the product's replies and forwards, the object model's reply
or forward of the same mail was displayed on screen, two lines were typed at Outlook's insertion point through Word's
own typing, and the window was closed discarding - 1,356 of each, and no crash, with the add-in's pane on every one
of those windows (5,425 .NET exceptions in that Outlook). So the crashing tests add something more than a compose
window shown or typed into. What they do and these loops do not: the new mails' windows beside the replies and
forwards, Word's whole layout read from every window and from every one of the product's drafts re-opened and
promoted after it is made, the test signature on half of the product's drafts, and a new source mail for each test.
That is where the next hunt would look.

**What the add-in's .NET exceptions are.** Both loops ran again for ten minutes with `-HuntTraceClr`, on
`OutlookAI-Indexed`: run `20261120-115913-indexed-3ca41927bf3c`, 445 promoted windows and 893 exceptions, and run
`20261120-121932-indexed-3ca41927bf3c`, 410 displayed and typed windows and 1,641. Every one was half of a pair on
Outlook's UI thread: a `RuntimeBinderException`, "'object' does not contain a definition for 'Visible'", thrown in
the getPressed callback of the compose ribbon's AI Assistant toggle, `Ribbon.GetAIAssistantPressed`, and the
`TargetInvocationException` that wraps it on its way back to Office, which no managed code catches. The add-in embeds
its interop types, so `control.Context` is `dynamic` there, `pane` is too, and `pane.Visible` is bound at run time
against VSTO's internal task-pane class, which the binder cannot see into. So on every compose window that has the
pane the toggle's pressed state cannot be read, and each refresh of its ribbon throws the pair: once per promoted
window, twice per displayed one, and never on a window without a pane. The crash does not need them: with the add-in
off it came all the same. The callbacks are bound when the add-in compiles since a095cbb (merged to master as
072e163); the frozen checkpoints still hold the build from before it.

**NoWindow was not run.** Its question - does the crash need Outlook's main window - can only be asked of something
that crashes: the loops never did, even windowed, and the tests that do crash display their compose windows by
design, which a window-less Outlook cannot be asked to do without showing windows.

**The ablations** (the coordinator's direction of 2026-11-18, evening): the crashing tests run with one of their steps
left out, to find the one the crash needs. `-HuntAblate` names it to the typed-text tests
(`HuntPlan.AblateVariable`, read by `T2/LiveQ149TypedTextTests.cs`):

| `-HuntAblate` | What the typed-text tests leave out |
| --- | --- |
| `new` | the new mail: only the reply and the forward are typed and made |
| `layout` | reading Word's layout: no paragraph is walked, in the typed window or in the product's drafts, which are still re-opened and promoted |
| `signature` | the test signature: the product's second draft of each kind is made without one, and none is made |
| `source` | a source mail of each test's own: the tests of a leg share the first one's |

And `-HuntVariant PersonTyping` asks the users' question directly: does a person typing in a compose window while an
agent drafts set it off? A compose window - a new mail or a reply, by turns - stays open on screen, a line is typed into
it before each of the product's replies and forwards, and it is closed discarding after five of them
(`HuntPlan.DraftsPerOpenWindow`).

**Three ablations, three crashes.** Each ran the legs above on `OutlookAI-Indexed` (`CP-24C-FROZEN-CLOCK`) at
a363a59, the add-in loaded, and each crashed on the same fault: an access violation writing 0x40008, at
`mso40uiwin32client.dll+0x11DA7E` in the first two and `+0x11D8C7` in the third, which left the kernel's callback as
0xC000041D. Counted as in the table of crashes above, up to the call that crashed:

| `-HuntAblate` | Run | Round | The product's, the object model's | The call that crashed |
| --- | --- | --- | --- | --- |
| `layout` | `20261120-093139-indexed-3ca41927bf3c` | 5 | 60, 25 | the product's reply, right after the test's own typed reply |
| `new` | `20261120-105752-indexed-3ca41927bf3c` | 2 | 25, 12 | the product's forward, right after the test's own typed forward |
| `signature` | `20261120-111457-indexed-3ca41927bf3c` | 18 | 258, 104 | the product's second forward, after its first was re-opened and promoted |

So the crash needs neither the new mails' windows, nor Word's layout read, nor the test signature. The first two
failed before Outlook was given anything to save (0x800706BE), the third where a draft may already have been saved
(0x800706BA). With them,
nine hunts of the crashing tests crashed eight times in 1,248 of the product's derived drafts: one in about 160.

**A person typing while the product drafts did not set it off.** Run `20261120-100036-indexed-3ca41927bf3c`
(`OutlookAI-Indexed`, three legs of 15 minutes) made 2,431 of the product's replies and forwards, each after a line
typed into the compose window open on screen - 487 windows, new mails and replies by turns, each closed after five
drafts - and Outlook did not crash.

**Re-opening and promoting each of the product's drafts is the step the crash needs.** Six loops on
`OutlookAI-Indexed` (`CP-24C-FROZEN-CLOCK`), the add-in loaded, each for up to two legs of ten minutes, ProductLoop
unless the first column says otherwise. "A typed window" is `-HuntShowEach -HuntTypeEach`, and "late" adds
`-HuntReleaseAfterClose`; "re-opened and promoted" is `-HuntPromoteAfter`, and "displayed" `-HuntDisplayEach`:

| Run | Before each draft | After each draft | Made | The crash |
| --- | --- | --- | --- | --- |
| `20261120-124029-indexed-4cd48e4fc28d` | a typed window, late | re-opened and promoted | 46 | the 47th, a reply, 120 s in |
| `20261120-125328-indexed-4cd48e4fc28d` | a typed window, late | - | 802 | none in 20 minutes |
| `20261120-132244-indexed-4cd48e4fc28d` | a typed window | re-opened and promoted | 290 | the 291st, a reply, 483 s in |
| `20261120-134124-indexed-4cd48e4fc28d` | - | re-opened and promoted | 120 | the 121st, a reply, 275 s in |
| `20261120-135734-indexed-fd92a6656f99` | - | displayed, and closed | 943 | none in 20 minutes |
| `20261120-142641-indexed-120fb2e003b9`, NoFormPage | - | re-opened and promoted | 1,825 | none in 20 minutes |

The three crashes met the fault of every one before them - an access violation writing 0x40008, at
`mso40uiwin32client.dll+0x11DA7E` in the first two and `+0x11D8C7` in the third, the kernel's callback left as
0xC000041D - in the product's next reply. So the step is the one the typed-text tests take to read every draft of the
product's (`Q149Editor.ReadLookOf`): re-opening it by its EntryID as soon as it is made and promoting its inspector
the product's way, `ComposeSurface.PromoteForWordEditor` - the windows that would show parked off screen, the
inspector activated, whatever became visible hidden with `ShowWindow` - then closing it. Without a typed window it
crashed all the same, and with one, whether that window let go of its Word document before or after it closed did not
decide it. The loops
share one source mail among all their drafts and pass the product no signature, so the crash needs neither a source
of each test's own nor a signature, and the source ablation was not run.

Promoting is not displaying. The product's drafts displayed the way the draft tools display them by default -
`Display()`, no window parked or hidden - and closed with `Close(olDiscard)` as the person would, did not crash in
943, and Outlook found the window open on each one. Nor did the object model's plain replies and forwards, promoted the
same way before each of the product's (1,704 above). Nor did NoFormPage's, re-opened and promoted after each: the
object model's direct route without the "Message" form page, 1,825 of them. In that last loop the add-in threw 115
.NET exceptions in all, where every other loop with a promoted window threw about two a window, so most of those
windows were closed before Outlook refreshed their ribbon; whether the form page the product adds, or the window
coming up whole, is what the crash needs is not settled by it.

In a windowed Outlook the product promotes nothing: it composes through the direct route and displays with
`Display()`. It promotes in an Outlook with no window, once a process, for that process's first draft (Q208 B), and
that was not hunted: NoWindow was not run. So none of the ways the product is used on a person's Outlook that these
hunts tried crashed it: the agent's drafts with display off (6,024) and on (943), and a person typing in a compose
window while the agent drafted (2,431).

**Since 2026-11-20 the live tests read a draft without promoting it** (the coordinator's direction):
`Q149Editor.ReadLookOf` and `LiveOutlookTestMailer.ReadDraftLook` read the editor directly, the inspector never
activated, as the product's direct route reads one in a windowed Outlook. So the legs above no longer take the step
the crash needs, and the Legs variant hunts tests that do not; `ProductLoop -HuntPromoteAfter` takes it on purpose,
through `Q149Editor.ReadLookOfPromoted`. The promotions that stay - the readers of Outlook's own signature engine, the
hunt's, the windowless cells W6 and W7, and `LiveDraftTests.ReplyDraft_ReadThroughThePromotion_LooksAsItDoesReadDirectly`,
which keeps the promotion exercised - say why beside them, and T1 `DraftReadPromotionTests` lists them.

**The product's own promotion did not crash Outlook in 100 cold starts.** Run `20261120-161450-indexed-dd3f2c65a4c3`
(`OutlookAI-Indexed`, `CP-24C-FROZEN-CLOCK`, at 6d883cd, the checkpoint's add-in loaded) ran `-HuntVariant ColdStarts`
as one leg. In 51 minutes it made 100 starts, each a new OUTLOOK.EXE with `-Embedding` and no window. The first stop
ended the runner's windowed Outlook with a WM_CLOSE after the S7 counts (0 Inspectors, 0 items in the Outboxes); at
every later one the Outlook before had ended by itself once its clients let go, and nothing was killed. In each start
the product promoted its reply, that process's first draft (100 of 100), and made the forward after it through the
direct route (100 of 100 not promoted): 200 drafts, every one deleted, none failed, and no crash and no dump, with the
debugger on every one of the run's 102 OUTLOOK.EXE processes. Outlook answered in a median 2.0 s; the promoted reply
took a median 20.9 s and the forward 0.6 s. None in 100 puts the rate under about 3 in 100 starts (95 %), which does
not rule out, for one promotion, a risk as small as the loops' - one crash in 47 to 291 promoted drafts. What it does
say is that the way the product promotes, once an Outlook and then on to the next draft, did not set the crash off in
100.

The guest's clock stood at its frozen date through all 100 starts and jumped 47.9 days (+4,138,140 s) to the real date
during the last: after start 100 read it, at 17:11:21 local time - 53.8 minutes after the restore at 16:17:32 - and
before the leg ended, at 17:13:13. That start was the slowest of the run: 34 s until Outlook answered, 38 s for its
reply. No draft of the loop depends on the date: each is a reply or a forward of the one mail the leg sent itself,
deleted as soon as it is made.

**With the signature on both drafts and the tested add-in loaded, it crashed nothing in 251 cold starts - 2026-12-16**
(the coordinator's decision). The 100 starts above made their drafts with `signature: null`, the hub's effective
default, and the hub has no default signature on these guests, so they carried none; a person's account usually has
one, and the product inserts it through the same code as a named one - `DecideSignature`, then `ReviseHeldDocument` and
`ComposeDocument.ApplySignature` - except that a default is left out where Outlook injected one itself or its file is
missing (read in the code, not measured with a real default). So `-HuntVariant ColdStarts -HuntSignature -WithAddIn
-HuntFirstChance` named the run's test signature, with its picture, on each start's reply and forward, took whether
each came back signed from the product's answer alone, nothing of the test's opening the draft between its calls, and
read after the drafts whether OutlookAI's add-in was connected. Runs `20261216-094456-indexed-552bd8b7214c` (three legs
of 20 minutes), `20261216-094457-unindexed-552bd8b7214c` (the same; its second leg refused to start, below) and
`20261216-103911-unindexed-dd58d584cd6e` (two legs of 10 minutes) made 251 starts: 122 on `OutlookAI-Indexed`, 129 on
`OutlookAI-Unindexed3`, each a new OUTLOOK.EXE with `-Embedding` and no visible window. The product promoted every
reply, 251 of 251, and made every forward after it through the direct route; all 502 drafts came back signed, none
failed, and the commit under test's add-in was connected in all 251 Outlooks. The debugger, on all 274 OUTLOOK.EXE
processes of the three runs, saw no access violation and wrote no dump; 271 exited with 0 and the last of each run was
detached when it ended. Outlook threw 526 .NET exceptions, about two a process, the add-in's. Outlook answered in a
median 1.85 to 1.88 s a leg, the promoted reply took a median 20.3 s, and the forward 0.43 to 0.45 s. Every run's
artifacts were PROVEN. None in 251 puts the rate under about 1.2 in 100 starts (95 %), and with the 100 unsigned starts
above, none in 351, under about 0.85 in 100. At the worst rate of the loops that promoted every draft, one crash in 47,
251 starts with none would have a chance of about 1 in 220; at their best, one in 291, about 2 in 5.

The second leg of `20261216-094457-unindexed-552bd8b7214c` refused to start: its count tripwire attached to the first
leg's last window-less Outlook while that Outlook ended by itself, once the first leg's test host had let go, and the
product said "Outlook exited while OutlookAI was waiting for it to finish starting". Since `853630f1` a cold-start leg
whose Outlook still runs ends with Outlook's window up again, through the shared graceful stop, and a windowed Outlook
outlives the test host: the second leg of `20261216-103911-unindexed-dd58d584cd6e` found it, with its one visible
window, and started.

**A frozen clock jumped in every hunt that ran past 35 minutes.** The guest's clock left its frozen instant for the
real date in the middle of all seven: `OutlookAI-Unindexed` and `OutlookAI-Unindexed3` (both `CP-18B-FROZEN-CLOCK`)
about 36 minutes into the suite, at the same guest time, and `OutlookAI-Indexed` and `OutlookAI-Indexed3`
(`CP-24C-FROZEN-CLOCK`) about 51 minutes in. The System log reads "The system time has changed to
2026-11-18T16:59:54.5Z from 2026-10-03T15:34:05.2Z ... Change Reason: System time synchronized with the hardware
clock. Process: '' (PID 4)". Hyper-V's time synchronisation is off on every guest, Windows' time service was not
running, sleep and hibernation are never allowed, there was no power event, and the host's Hyper-V log has no save,
restore or checkpoint of the VM then. The runner saw each one (`clock MOVED` on the summary's clock line). In those
runs a deadline on the guest's clock ended the hunt's rounds after the leg in progress, and the debugger's watch at
once; both count on a stopwatch since e05a423. Every run restores the frozen checkpoint at REST, so no jump outlived
its run. But any run that lasts that long on a frozen guest meets Outlook at the real date, with its test data 46 days
old, for the rest of the run. Why the kernel resyncs from the virtual clock then is not known.

**A crash with nothing promoted, as far as the run shows, 2026-12-15.** Stream R1's run
`20261215-145819-unindexed-942468461835` on `OutlookAI-Unindexed3` (`CP-18B-FROZEN-CLOCK`, at 95741ed, with that
commit's add-in installed over the checkpoint's) was an ordinary run of the suite, not a hunt. OUTLOOK.EXE pid 9136,
which the runner had started with its window on the Inbox at 16:58:30 guest time, crashed at 17:04:53: an access
violation at `mso40uiwin32client.dll+0x11DA7E` (`0xc0000005`, Office 16.0.17932.20996), the first catch's offset.
WER's report names the same process - its `AppSessionGuid` begins with 0x23B0, 9136 - and reads `IsFatal` -1.

* **No dump.** The arming read `VERDICT: ARMED` and no `WerFault.exe` was left, yet the dump folder stayed empty.
  Event 1000 read `0xc0000005`, not `0xC000041D`, and the report `IsFatal` -1: the signs of the two crashes without a
  debugger above. That is a match of signs; that Windows reported this one from the kernel's callback, the path on
  which no local dump was written, is inferred as it was there. Only a debugger on Outlook, as in the hunts, has
  caught this crash's dump.
* **The call that failed.** 5.7 s into
  `LiveSignatureTests.ReplyDraft_WithSignature_InsertsAboveQuote_ThenUpdateSwapsItForAnother_ThenNoneRemovesIt`, the
  test U's and R1's crashes of 2026-11-18 struck at the same point: the product's forward with a signature
  (`MailService.ForwardDraft`, `CreateDerived`), with `0x800706BA` and the catch-all "a draft may have been saved".
  Just before it the product had made the test's reply with a signature, and the test had read that reply's layout
  with `LiveOutlookTestMailer.ReadDraftLook`: the draft re-opened by its EntryID, `WordEditor` read with the inspector
  never activated and no "Message" form page added (`Q149Editor.ReadEditor`), then closed. `0x800706BA` is also what
  a call meets when Outlook has already gone, so the crash may have struck as that read's inspector closed rather
  than inside the forward; the logs cannot tell which.
* **Nothing promoted, as far as the run shows.** No draft's route is recorded - not in the console, the guest's
  log or the test host's logs. Outlook showed its window: the runner saw it come up, and `LiveShowMeTests` used the
  active Explorer at 17:02:52 and passed. So by Q208 B's rule the product took its direct route for every draft. It
  promotes in an Outlook with a window in two ways only, and neither leaves a record: after a direct read was refused
  in that Outlook, and when reading Outlook's windows fails, which counts as no window. Every draft test before the
  crash passed. No test before it promoted in that Outlook: `LiveDraftTests.ReplyDraft_ReadThroughThePromotion_LooksAsItDoesReadDirectly`,
  the one that keeps the promotion exercised, ran at 17:06:24 and failed on the dead Outlook, and the Q149 and hunt
  tests did not run.
* **Not the first draft.** From 17:00:22 the tests before it in that Outlook made the product's drafts: six calls of
  `new_draft` in `LiveFolderScopeTests` and `LiveFolderIdentityTests`, ten in `LiveUpdateDiscardTests` - nine new
  mails and a reply, most of them re-opened by the product's `update_draft` - two new drafts in `LiveSignatureTests`,
  and the reply just before the forward: 19 by the calls in the source of tests that all passed.
* **What it changes.** The ablations above found the crash needs each of the product's drafts re-opened and promoted,
  and the 2026-11-20 paragraph above that the live tests, reading directly, no longer take that step. Here, by the
  run's records, nothing was promoted or displayed, and Outlook crashed in the same test as on 2026-11-18. The drafts
  were re-opened only directly: by the product's own route, which adds the form page, and by the test's read, which
  does not. So the crash does not need a promotion, unless an unrecorded one happened. Whether it needs a re-open,
  and how often the product's own `reply_draft`, `update_draft` and `forward_draft` meet it in an Outlook with its
  window, was never hunted: one crash neither shows nor rules it out.

**The agent's pattern, read directly, did not crash - 2026-12-15** (the coordinator's decision on stream K2's question 5,
option (b)). Stream R1's suite run `20261215-145819-unindexed-942468461835` had crashed Outlook in the product's forward
with nothing promoted, as far as it recorded, right after the product's reply and the test's direct read of it. So
`-HuntVariant AgentLoop -HuntReadAfter` hunted the product's drafts the way an agent makes them: `reply_draft` of one
source mail, `update_draft` of that reply (its body replaced), then `forward_draft`, display off, in the runner's
windowed Outlook with its main window on the Inbox. Every draft and every update was re-opened by its EntryID as soon as
it was made and its editor read directly - the inspector never activated, Word's layout walked, the inspector closed
discarding - as the live tests have read drafts since 2026-11-20. A debugger was on every OUTLOOK.EXE, the add-in as the
checkpoint holds it, and each run went three legs of 20 minutes in one Outlook process:

| Run | Guest | The product's replies, updates, forwards | Read directly after | Failed | The crash |
| --- | --- | --- | --- | --- | --- |
| `20261215-193614-indexed-89409697c076` | `OutlookAI-Indexed` (`CP-24C-FROZEN-CLOCK`) | 1,123, 1,122, 1,121 | 3,366 | 0 | none, no dump |
| `20261215-204414-unindexed-89409697c076` | `OutlookAI-Unindexed3` (`CP-18B-FROZEN-CLOCK`) | 1,053, 1,050, 1,050 | 3,153 | 0 | none, no dump |

That is 6,519 of the product's calls - 4,347 drafts and 2,172 updates - each re-opened and read directly, and no crash.
The loops that promoted each draft instead crashed within 46 to 290 drafts; none in 4,347 puts the direct pattern under
about one crash in 1,450 drafts (95 %). In each run every leg made fewer drafts than the one before - 1,637, 1,024 and 705
calls on the indexed guest, 1,348, 958 and 847 on the unindexed - in the same Outlook process; why was not looked into.

What the loop did not do that R1's crashing test did: put a signature on its drafts - the hub has no default signature
on these guests (`LiveDraftOptionsTests.NewDraft_Hub_NoConfiguredSignature_BodyOnly_NoBogusInjection` holds it to
that), so the product inserted none, where the test named its test signature on both drafts - send itself a new source
mail for each test, and do the suite's other work in that Outlook first. Whether one of those is what that crash needed is
not settled by this.

**With a signature on every draft, the agent's pattern crashed Outlook twice - 2026-12-15** (the coordinator's decision
on stream K2's question 6, option (b)). The block above named a signature as the first thing R1's crashing test did and
the loop did not. So the same loop, at adfcbcf7, ran again with `-HuntSignature`: each leg made the run's test signature
through `TestSignature` - an `OutlookAI-McpTest-` name, an `.htm` that shows a 1x1 PNG from its `_files` folder - named
it on every `reply_draft`, `update_draft` and `forward_draft`, and deleted it when the leg ended. On the update the reply
already carries that signature, and the product replaces it: `ComposeDocument.ApplySignature` deletes the `_MailAutoSig`
region and inserts the file again. So every one of the product's calls inserted the signature through Word's
`InsertFile`, with `EmbedLinkedPictures` after it. `update_draft`'s description tells an agent to omit the signature to
keep the one the draft has; naming it there was chosen to put the insertion in every call. Every draft and update was
read directly after, as in the block above, with a debugger on every OUTLOOK.EXE, and each run was to go three legs of
20 minutes:

| Run | Guest | The product's replies, updates, forwards before the crash | Signed, read and found | The crash |
| --- | --- | --- | --- | --- |
| `20261215-231409-indexed-1f26a2788bb0` | `OutlookAI-Indexed3` (`CP-24C-FROZEN-CLOCK`) | 18, 17, 17 | 52 of 52 | in the 53rd call, an `update_draft`, 50 s into the first leg |
| `20261215-232446-unindexed-1f26a2788bb0` | `OutlookAI-Unindexed` (`CP-18B-FROZEN-CLOCK`) | 91, 90, 90 | 271 of 271 | in the 272nd call, an `update_draft`, 188 s into the first leg |

* **Every call before the crash did what it should.** None failed; the product said the signature was applied on each,
  the direct read found the signature's marker text in Word's layout of each, and each update kept its draft's EntryID
  (17 of 17, 90 of 90). The 53rd and the 272nd call, each the update of the leg's latest reply, failed with "Outlook
  failed part-way through the revision (COMException 0x800706BA)" in a `DraftRefusedException`. The loop's catch did not
  name that type, so the leg ended with no failure line, no summary and no end readings, and the test failed on the
  exception rather than the "OUTLOOK.EXE ended" assert; the catch names it now. The runner stops a hunt at its first
  dump, so each run went one leg.
* **The fault and the dumps.** Both are this section's crash: a first-chance access violation at
  `mso40uiwin32client.dll+0x11D8C7`, in the function at `+0x11D74C`, `lock inc dword ptr [rbx+8]` with `rbx` 0x40000,
  WRITING 0x40008, which left the kernel's callback as `0xC000041D`; event 1000 read `0xc000041d` at offset `0x11d8c7`.
  The two Outlook processes had been up 2.2 and 4.3 minutes. The debugger's first- and second-chance dumps and WER's
  own, 914 and 922 MB each, are kept whole in each run's `dumps\<guest>\` with their reports (`OUTLOOK.EXE.9756.*`,
  `OUTLOOK.EXE.6656.*`), WER's report in its `wer\<guest>\` and the debugger's log in its
  `results\<guest>\first-chance.log`.
* **The stack**, the same in both but for the depth of the tree walk: Outlook's main thread, its message loop
  dispatching an incoming COM call - `combase!CStdStubBuffer_Invoke`, `rpcrt4!NdrStubCall3` and two more `rpcrt4`
  frames, then nine of `combase`'s own code - into `OUTLOOK.EXE+0x208600`; six more Outlook frames,
  `mso98win32client.dll` and `mso.dll`, and `mso40uiwin32client` destroying a window (`NtUserDestroyWindow`), whose
  kernel callback re-entered `mso40uiwin32client`'s window procedure (`+0x1D66D0`); that walked its tree of UI elements
  (`+0x66510`), six levels deep in one run and one in the other, to the bad pointer. `+0x208600` is Outlook's
  `Release`: it fills slot 2 of 131 of the 132 vtables in the image whose slot 6 is `+0x207C60`, the `IDispatch::Invoke`
  4.6 found - read from both dumps' memory. So Outlook crashed as another process let go of one of its objects, whose
  last release tore down an Office window. The third catch above died on the same path beneath an object-model call;
  here no `oleaut32`, no `Invoke` and no Word (`WWLIB.DLL`) are on the stack.
* **The release was the update's own, as far as the code and the times show.** Had Outlook already gone when the update
  began, the update would have failed with another message: its open by EntryID, its checks after it and its inspector
  each turn a failure into their own ("could not be opened", "already been sent", "would not open the draft's editor").
  "Part-way through the revision" comes from a COM failure after those, so Outlook answered them. From the access
  violation the update then waited, through the debugger's dumps, until Outlook's process ended, 37 s and 24 s later,
  and the test failed 0.5 s and 0.3 s after that. `0x800706BA` is what a call meets once Outlook has gone, not the
  in-flight `0x800706BE` of the first catch's `Forward()`, and a release reports no failure. The likeliest reading: the
  update's revision closed its inspector with `olSave` and released it (`ReviseHeldDocument`), Outlook crashed in that
  release, and the re-open that follows met `0x800706BA`. That the object was the inspector is inferred from the window
  its release destroyed.
* **The guards held.** The fixture printed that the Signatures folder outside `OutlookAI-McpTest-` stayed bit-identical
  and every signature setting in the registry as before (rule 6). The sweeps found 9 and 119 tagged artifacts on the hub
  and purged them, leaving 0, and the post-run census found no failure. A leg leaves its replies and forwards and 2, and
  every earlier leg's sweep found exactly that; these found fewer than the 37 and 183 that makes. Why is not known. The
  four .NET exceptions each summary counts were thrown in the Outlook the teardown started after the crash; the Outlook
  that crashed threw none.
* **What it changes.** Without a signature the loop made 6,519 calls and Outlook did not crash; with it, Outlook crashed
  in the 53rd and the 272nd, 325 calls in all. Were a signed call no likelier to crash, both crashes falling among those
  325 of 6,844 calls would have a chance of about 0.2 %. So the signature is the ingredient R1's test had and the loop
  lacked, and the crash came with Outlook's window up and nothing promoted by the hunt, where the product reads directly
  (Q208 B). R1's crash, the product's forward with a signature failing with `0x800706BA` and "a draft may have been
  saved", fits the same reading: the creators revise through the same `ReviseHeldDocument`. What these runs cannot
  separate: the signature was inserted on the creators and again on every update; both crashes struck at an update,
  R1's at a forward, so not one kind of call; and the picture, Word's `InsertFile`, the replaced region and the test's
  read of each draft just before were in every call. The runs without a signature had used `OutlookAI-Indexed` and
  `OutlookAI-Unindexed3`, these the other guest of each kind, from the same checkpoints, and at a commit whose draft and
  compose code is the same by the diff. And a reply or forward with no signature named inserts the account's default
  signature, where one is set, through the same `ApplySignature` (`ComposeReopened`, read in the code); how often real
  use meets the crash was not measured.
* **The slowdown, as far as these runs show.** Both ended in their first leg, so they give no rate from leg to leg. The
  readings are new at this commit, with nothing to compare them with in the runs without a signature. On the unindexed
  guest, at the start and after 100 and 200 calls, Outlook held 2,549, 4,520 and 6,252 handles, about 18 more a call
  with no inspector open, and 98, 137 and 144 MB of private bytes; the hub's Deleted Items held 0, 66 and 133 items, the
  drafts deleted so far. Not looked into.

**Which part of the agent's pattern sets the crash off - 2026-12-16** (the coordinator's decision on stream K2's
question 7, option (a): find it before any change to the product). Every hunt below tested one product, master
`b8934fce`, which gives text drafted above a signature Word's Normal style (Q222 (a)) and so makes more Word calls on
the signed path than the code the two crashes above ran. Every run used the two guest copies that had run the loop
without a signature clean, `OutlookAI-Indexed` (`CP-24C-FROZEN-CLOCK`) and `OutlookAI-Unindexed3`
(`CP-18B-FROZEN-CLOCK`), named with `-VMName`, with a debugger on every OUTLOOK.EXE and at most three legs of 20
minutes. Two switches are new. `-HuntUpdateBodyOnly` has the loop's update change the body and name no signature, as
`update_draft`'s description tells an agent, so the product keeps the signature the reply carries.
`-HuntSignatureWithoutPicture` makes the test signature without its PNG. The baseline ran at `acfeb3ea`, the arms at
`f6d36c4e`, the diagnostics at `5f64fbc4` and `aca89b17` and the control without a signature at `d0e48229`; each of
the first four adds to the test alone - a census, thread names, a released column, lookups by EntryID and, after a
crash, a restart of Outlook through the tested helper - and the fifth to this runbook alone.

| Arm | Beside `-HuntVariant AgentLoop` | Guest | Run | The product's calls | Outlook |
| --- | --- | --- | --- | --- | --- |
| Baseline, the runs above again | `-HuntReadAfter -HuntSignature` | `OutlookAI-Indexed` | `20261216-010422-indexed-84aa862ce27a` | 82 | crashed in the 83rd, an `update_draft`, 70 s in |
| | | `OutlookAI-Unindexed3` | `20261216-010444-unindexed-84aa862ce27a` | 58 | crashed in the 59th, an `update_draft`, 40 s in |
| What an agent does | `-HuntSignature -HuntUpdateBodyOnly` | `OutlookAI-Indexed` | `20261216-012636-indexed-13c229da7e7a` | 4,865 in 3 legs | no crash |
| | | `OutlookAI-Unindexed3` | `20261216-012704-unindexed-13c229da7e7a` | 5,387 in 3 legs | no crash |
| The read, the update body only | `-HuntReadAfter -HuntSignature -HuntUpdateBodyOnly` | `OutlookAI-Unindexed3` | `20261216-023943-unindexed-13c229da7e7a` | 43 | crashed in the 44th, an `update_draft`, 33 s in |
| The same, the signature without its picture | `-HuntReadAfter -HuntSignature -HuntUpdateBodyOnly -HuntSignatureWithoutPicture` | `OutlookAI-Unindexed3` | `20261216-025505-unindexed-13c229da7e7a` | 37 | crashed in the 38th, an `update_draft`, 25 s in |
| No read, the update inserting the signature again | `-HuntSignature` | `OutlookAI-Indexed` | `20261216-023919-indexed-13c229da7e7a` | 5,067 in 3 legs | no crash |
| What an agent does, each draft displayed | `-HuntSignature -HuntUpdateBodyOnly -HuntDisplayEach` | `OutlookAI-Unindexed3` | `20261216-030600-unindexed-13c229da7e7a` | 2,124 in 3 legs | no crash |
| | | `OutlookAI-Indexed` | `20261216-034722-indexed-13c229da7e7a` | 2,143 in 3 legs | no crash |
| Diagnostic, the read, the update body only | `-HuntReadAfter -HuntSignature -HuntUpdateBodyOnly` | `OutlookAI-Unindexed3` | `20261216-041229-unindexed-5b322a431d99` | 22 | crashed in the 23rd, an `update_draft`, 17 s in |
| | | `OutlookAI-Unindexed3` | `20261216-044357-unindexed-0647721c5012` | 160 | crashed in the 161st, an `update_draft`, 112 s in |
| | | `OutlookAI-Unindexed3` | `20261216-050234-unindexed-0647721c5012` | 28 | crashed in the 29th, an `update_draft`, 21 s in |
| Diagnostic, the baseline's arm | `-HuntReadAfter -HuntSignature` | `OutlookAI-Indexed` | `20261216-045913-indexed-0647721c5012` | 31 | crashed in the 32nd, an `update_draft`, 31 s in |
| Without a signature, the read after each call | `-HuntReadAfter` | `OutlookAI-Unindexed3` | `20261216-053340-unindexed-27cb8a289b92` | 1,931 in 1 leg | no crash |

* **The copy was not the cause, and today's product crashes the same way.** The baseline crashed both copies that had
  stayed clean without a signature, sooner than the runs above: after 82 and 58 calls, each signed, read and its
  signature found, in an `update_draft`, at `mso40uiwin32client.dll+0x11D8C7`, writing 0x40008. With the loop's catch
  fixed, each failed update left its line, "The draft revision did not answer, so WHETHER IT WAS APPLIED IS UNKNOWN",
  after 27.5 and 25.2 s.
* **What an agent does crashed nothing in 10,252 calls.** A reply and a forward each naming the test signature, between
  them an update of the reply's body alone, and nothing read after any call: 6,836 signed drafts, every signature
  applied, and 3,416 updates, none failed, no first-chance access violation and no .NET exception in Outlook, one
  Outlook process on each guest for the whole hour. The ten runs with the read and a signature, the two of 2026-12-15 on
  the older code among them, made 52, 271, 82, 58, 43, 37, 22, 160, 31 and 28 calls before the one that crashed: 10
  crashes in 794 calls. Had a call of the agent's pattern that chance, 10,252 calls with no crash would have a chance of
  about 4 in 10^57; at 95 % its rate is below one crash in 3,400 calls.
* **With each draft displayed, as the tools' default is, it crashed nothing either: 4,267 calls**, 2,124 on
  `OutlookAI-Unindexed3` and 2,143 on `OutlookAI-Indexed` - 2,844 signed drafts, every signature applied, and 1,423
  updates of the body alone, none failed. The loop closed each window, discarding nothing, before its next call, as a
  person who closed it would. So the tools' default flow was not run: with `display` left on, the reply's window is
  still open when the agent's `update_draft` comes, and `update_draft`'s description expects that. Read from the code,
  the update takes the same route on an open draft - the draft opened by its EntryID, one `GetInspector`, the editor
  read directly, `Close(olSave)` - so it meets either the open window's inspector or a second one beside it; which, and
  what that does, was not measured.
* **With the reply's window left open through its update, the tools' default flow, it crashed nothing: 3,871 calls**,
  1,925 on `OutlookAI-Indexed` and 1,946 on `OutlookAI-Unindexed3`, at `b843a994` with `-HuntKeepReplyOpen` - 1,293
  replies and 1,289 forwards, each signed, and 1,289 updates of the body alone, none failed, no first-chance access
  violation, and every leg's sweep ending at zero. Every update found the reply's window open and replaced it: the
  window it found was hidden after it and another one shown, and the close after it found one window on the draft,
  never two. Outlook kept up to 33 such hidden compose frames beside its Explorer. The add-in was the one each guest's
  checkpoint holds, not the tested commit's. Outlook gained 14.8 to 15.7 handles a call, from 2,719 to 32,021 and from
  2,510 to 32,303.
* **With the window opened by `open_in_outlook` instead, and the tested commit's add-in loaded, it crashed nothing
  either: 4,988 calls**, 2,493 on `OutlookAI-Indexed` and 2,495 on `OutlookAI-Unindexed3`, at `9af15533` with
  `-HuntOpenInOutlook -WithAddIn` - 1,665 replies, each made with display off and then shown by the product's own
  `open_in_outlook`, a window opened by the item's EntryID by a call of its own; 1,663 updates of the body alone with
  that window open; and 1,660 forwards. Every reply and forward was signed, no call failed, there was no first-chance
  access violation and no .NET exception in Outlook, and every leg's sweep ended at zero, the ledger's by EntryID
  included. Every update found
  the window open and replaced it, as with the reply's own window. OutlookAI's add-in, the commit under test's, was
  connected at the start and the end of every leg. Outlook gained 15.0 to 15.6 handles a call, from 2,703 to 40,703 and
  from 2,485 to 40,640. Together with the run above, 8,859 calls with the window kept open through the update crashed
  nothing; at the rate of the runs with the read and a signature, one crash in 79 calls, that would have a chance of
  about 2 in 10^49, and at 95 % its rate is below one crash in 2,950 calls.
* **The read is what it takes; the signature's picture and its second insertion are not needed.** With the read after
  each call and the update changing the body alone, Outlook crashed in the 44th call, again an update, after 15 replies,
  14 updates and 14 forwards, each signed, read and its signature found, and each update keeping it; the three
  diagnostics with that arm crashed the same way, in the 23rd, 161st and 29th. Without the signature's picture it
  crashed in the 38th, again an update. With no read and the update naming the signature, so that each of the 5,067
  calls inserted it through Word and each update replaced the region the reply had, Outlook did not crash. Without a
  signature, the loop with the read made 1,931 calls in its 20 minutes on `OutlookAI-Unindexed3` at `d0e48229`, the same
  product, each read directly after, with no crash, where with a signature it had crashed that guest in all six runs,
  after 22 to 160 calls; at one crash in 79 calls, 1,931 with none would have a chance of about 2 in 10^11. The runs of
  2026-12-15 without a signature had made 6,519 such calls with no crash, on the older code. So it takes the signature,
  without its picture, and the test's read together.
* **The release that crashes Outlook is the update's own.** In all ten dumps the incoming call is `IRundown`'s method 5,
  `RemRelease`, read from the call's message on the heap: one interface pointer, whose IPID names Outlook's process and
  its main thread, with 5 public and no private references - the client's whole marshaled reference. The object it
  finally released has the vtable at `OUTLOOK.EXE+0x1D47F30`, 52 slots, and at +0x80 a pointer to the IID of
  `_Inspector`, `00063005-0000-0000-C000-000000000046`. The message's `LOCALTHIS` gives the calling thread. The four
  dumps from before `f6d36c4e` cannot name it, because those runs did not record the test host's threads. The six since
  can: threads 6020, 5684, 9512, 6832, 7752 and 1468, each an `OutlookAI.ComGateway.Sta` that appeared during the leg,
  stood in the failure line's list and was gone at the summary - in every leg such a thread appears with the leg's first
  product call and runs every one of them. The test's read ran on `Q149.Probe.Sta`, 1412, 5244, 5884, 6444, 5736 and
  5068; no release of the read's objects comes from the product's thread. The times agree: in the eight runs whose
  failure line survived - the two above lost theirs - the access violation came 0.05 to 0.58 s after the failed update
  began, if each failed as soon after Outlook's exit as the baselines' did, where an update took 0.27 to 0.45 s at the
  median - at the update's end, where `ReviseHeldDocument` closes its inspector with `olSave` and releases it. So the
  read does not crash Outlook itself: it leaves something behind that the update's own release of its inspector meets.
  What, is not known. The read differs from the product's own revision, which opens an inspector on the same draft just
  as directly, in three ways: it runs on another thread of the test host, it closes discarding, and it walks Word's
  layout. None of the three was tried alone.
* **After a crash the hub had lost the leg's newest drafts for good, and kept one item it no longer listed.** At
  `aca89b17` the teardown looked up the source and every draft the leg had made by EntryID - before the source's delete,
  right after the sweep, a minute and three minutes after it, and in an Outlook restarted through `LiveOutlookRestart` -
  beside a census of the sweep's folders and of the whole store each time. The leg that crashed 112 s in kept the 57
  drafts it had made by its 59th second, each listed where it was, and lost the 50 made after: none of them opened by
  its EntryID. The two legs that crashed within 31 s, one on each guest, lost every draft they had made, 21 and 19, none
  opening. The two runs above looked nothing up by EntryID, so for their 9 of 37 and 119 of 183 this rests on the same
  shape: drafts the store no longer holds, as the baseline's census on `OutlookAI-Indexed` showed too, where the leg's
  last 14 s were gone. In both short legs, though, the source - delivered seconds before the leg began - opened by its
  EntryID in the Inbox while the Inbox's table did not list it, from the first look after the crash. Deleted by its
  EntryID, it opened in Deleted Items, and no table in the hub's whole store listed it right after the sweep, a minute
  later or three minutes later: the sweep reported zero tagged artifacts while one was in the store. In the restarted
  Outlook, Deleted Items listed it, the census found it and the sweep took it. The diagnostic at `5f64fbc4`, 17 s into
  its leg, left the source in no table of the whole store either, and the three crashes before it on
  `OutlookAI-Unindexed3`, 25 to 40 s in, in none of the sweep folders' tables, the only ones their census read. The
  proof of zero artifacts reads the tables, so after a crash it can pass while a tagged item is in the store. Only the
  compose collection's teardown looks the run's items up by EntryID and restarts Outlook, and only when Outlook started
  during the collection; no other fixture does. Not measured on the Exchange VM, where the hub is a cached store.
* **Since `69cf3e96` every collection looks the run's items up by EntryID, and restarts Outlook after any unexpected
  end** (question 9 (a), decided by the coordinator on 2026-12-16; `T2/LiveArtifactLedger.cs`). Each helper that makes,
  changes, reads or deletes an item by its EntryID records it in a ledger in memory, after its write guard. At the end of
  the run's last collection, after the folders' sweep, the ledger's sweep looks each item up by its EntryID and removes
  one that still opens when its subject carries the tag and a marker it was recorded with. Every OUTLOOK.EXE is held by a
  process handle; one that ends with an exit code other than 0 or one not read - through the suite's own stop too, since
  2026-12-29, when an Outlook that crashed as the stop closed its window had gone unreported - has
  the run's items swept at that collection's end, Outlook restarted through the tested helper and swept again, and the
  guest runner calls zero artifacts PROVEN only when that last sweep left nothing open. On `69cf3e96` the reproducer -
  the agent's loop with the read and a signature, on `OutlookAI-Unindexed3` - crashed Outlook after 193 calls, with exit
  code 0xFF, the debugger's. This time every table listed what the store held - the source in the Inbox and its sent
  copy, 126 drafts in Deleted Items and one in Drafts - and the two newest drafts were gone, as before. The folders'
  sweep took the 129 tagged items. The ledger looked the run's 130 items up by EntryID after the
  crash and again in the restarted Outlook, found none still open, and the run read PROVEN. Full tiers passed on
  `OutlookAI-Indexed`, 179 of 179, and on `OutlookAI-Unindexed3`, 130 of 130, both PROVEN, with up to 117 and 80 items
  looked up in one sweep and none found, no Outlook end reported and nothing refused in the identity tests' store. The
  build VM passed the whole non-live suite, 5,338 tests, and every self-test.
* **Handles.** Without the read, Outlook gained 12.3 to 12.6 handles a call in every leg of the agent's pattern, 13.3 to
  13.5 with the update inserting the signature again, and 16.2 to 17.0 with each draft displayed, with no inspector open
  at any reading and no plateau: 2,729 to 63,583 on `OutlookAI-Indexed` over 4,865 calls and 2,503 to 70,270 on
  `OutlookAI-Unindexed3` over 5,387, while their private bytes rose from 98 to 216 MB and from 97 to 213 MB. The runs
  above, with the read, gained about 18.5 a call, and the control with the read and no signature 14.8, 2,523 to 31,028
  over 1,931 calls. The slowdown went on from leg to leg although each sweep emptied Deleted Items: on
  `OutlookAI-Indexed`, 49 s for 100 calls at the start, 70 s at the end of the first leg, 100 s at the end of the third.
  Taken apart in 4.18: Outlook keeps them, whoever makes the calls.

**The drafts as they are written since 2026-12-29 crashed nothing in 1,552 calls.** Since question 223 a draft is saved and
opened again before it is written, has no "Message" page while it is written, is read back from the mailbox after its last
save, and stays in its window when a person has it open (section 4.22). The agent's loop with a signature ran again on that
code, `933d69c3`, 20 minutes each way, a debugger on every OUTLOOK.EXE, Office LTSC 2024:

| Run | Guest | Beside `-HuntVariant AgentLoop -HuntSignature -HuntUpdateBodyOnly` | The product's calls | Outlook |
| --- | --- | --- | --- | --- |
| `20261229-054642-indexed-e0c1c6c348ac` | `OutlookAI-Indexed` | - | 1,051, none failed | no crash |
| `20261229-054643-unindexed-e0c1c6c348ac` | `OutlookAI-Unindexed` | `-HuntDisplayEach -HuntKeepReplyOpen` | 501, none failed | no crash |

In the second every one of the 167 updates found the reply's window open and left it open, the same window, with no second
one beside it. At one crash in 79 calls, the rate of the loops with the test's own read, 1,552 calls with none would have a
chance of about 3 in 10^9; at 95 % the rate is below one crash in 500 calls. They were run because the first live run of
`LiveDraftAsAskedTests` crashed Outlook once (`20261229-034221-indexed-73b67ff54c3c`), in a `forward_draft` with a signature,
the fifth draft or update of a test in which somebody types in Outlook. It is this section's crash: Windows' report of it
has the same module of the same Office build, the same exception at the same offset (`mso40uiwin32client.dll+0x11DA7E`),
`IsFatal` -1 and no dump. That test looks into no draft, but the one before it, in the same OUTLOOK.EXE by the report's
process id, had read and changed signed drafts in their windows through Word: this section's read by another program than
the product. The same test passed on Office LTSC 2021, 18 calls. Since then each test of that class that looks into a
window leaves the next one another Outlook.

**Three that write in one signed draft at once crashed nothing in 42 rounds - 2026-12-29.** What that test did before the
crash OutlookAI can do too. `update_draft` on a signed draft that a window shows makes the same calls from outside Outlook:
it finds the window, reads the mail in it through Word and puts a text there. Two AI chats are two such programs, and the
pane writes in the same document from inside Outlook. Only the test left its change unsaved and closed the person's window
with `Inspector.Close(olDiscard)`; the server saves each change and closes no window of a person's. So
`20261229-082219-indexed-83c3950418c8` (`OutlookAI-Indexed`, Office LTSC 2024, with the add-in, PASS; the measuring code is
commit 83c39504, never merged) let three write in the same signed draft at once: a mail server's `update_draft`, a second
one's, and the pane's "Edit current draft". Beside the 42 rounds of that it made 42 replies and 41 forwards. No crash, no
dump, and no .NET exception in Outlook. The pane finished 42 of 42. The first server finished 38 and answered the other 4
with "NOT WHAT WAS ASKED", because the text of another was in the draft. The second finished 38 and answered 4 with
"NOTHING OF THIS CALL WAS SAVED": Word refused it 40 to 150 ms after the first one's text (0x800A16C1, 0x800A1735). The two
servers were two mail services in one test process, each with a COM thread of its own, and not two programs. At one crash
in 79 calls, 42 rounds say little: the longer loop is commit 3e98bcfb, for a night.

**Another crash, not this one: Outlook can crash as it closes, after two mails that had an Office object and a chart in
them - the cause found 2027-01-01.** OUTLOOK.EXE crashed at `combase.dll+0x19DA08` four times, each time as
`LiveOutlookRestart.Stop` had just closed its last window for `LiveDraftWindowPlaceTests`:
`20261229-085148-indexed-44e9dd5757ab` (Office LTSC 2024), and on LTSC 2021 `20261231-144334-unindexed-3773e7d45fd7`,
`20261231-182808-unindexed-19aaaaa9420c` and `20261231-222752-unindexed-ca3356a741c0`. About 2,000 other ends of Outlook
in the kept runs went well.

*What happens* (the four dumps, and breakpoints of the hunt's debugger on LTSC 2021). Outlook counts the windows it has in
use, main windows and mails alike. When the last one closes and the count comes to nothing, Outlook destroys the hidden
windows it keeps for its next mail, with Word's documents in them. Then it has Word shut Visual Basic for every document
that is left, and then has Word close those. Two things together make the crash:

- *The count is too low.* When a mail with an Office object and a chart in it is closed, Outlook often counts its window
  off twice: it does not hide the window the first time, finds it still on the screen a moment later and closes it again.
  After two such mails the last window takes the count from -1 to -2, so the kept window stays. The count is -2 in all
  four dumps.
- *The kept window's document was given out.* A window keeps one document for all its mails. Once a mail was shown in it
  and a program had the document through `WordEditor`, Word holds a COM pointer into the object that Visual Basic has
  around it, and lets go of it as it closes the document. By then Visual Basic is shut and that object is gone.

*How to bring it on* within a minute, on `OutlookAI-Unindexed3` from `CP-18B-OFFICE2021`: put an Excel sheet and a chart
into a few mails in their windows, save and close them, show one more draft, close it, and end Outlook. In
`20270101-032731-unindexed-9f1ee273e4bf`, `20270101-043843-unindexed-7417f1cd8c16` and
`20270101-050332-unindexed-c41fd9fe0338`:

| Put into one mail | Mails counted off twice |
| --- | --- |
| a sheet and a chart | 34 of 80 |
| a chart, or two | 1 of 42 |
| a sheet, or two | 0 of 30 |
| nothing | 0 of 6 |

| How Outlook ended | Crashed |
| --- | --- |
| two mails or more counted off twice, the kept window's document given out | 6 of 6 |
| two or three counted off twice, its document given to nobody | 0 of 3 |
| three counted off twice, no mail ever shown in it | 0 of 1 |
| one or none counted off twice | 0 of 32 |

It goes with the time a close takes: of the mails with both, all 29 that took two seconds longer to close were counted off
twice, and 5 of the other 51. What makes a close take longer was not found.

*What a person loses:* nothing that was found. The crash comes after the last window has closed. No folder had an item
fewer, no window of Windows' or Office's stood in the way, and the next start went without a question.

*Whose fault.* Outlook's: it counted wrong with OutlookAI's add-in switched off too, and OutlookAI puts no Office object
and no chart into a mail. But OutlookAI gives documents out: the mail server for every draft, the pane when the AI writes.
So it can be OutlookAI that makes the second condition true. The add-in alone, with its pane unused, asked for no
document.

*What keeps it away, and why OutlookAI does not do it.* Making the kept window anew after the last mail has closed: no
mail was ever shown in the new window, so Word does not hold its document. In `20270101-054406-unindexed-06f55cffa984`
mails with both were made until the count was two too low, one more draft was shown and closed, and Outlook was ended:
with `KeptComposeWindow.Renew` after that draft it ended well, 3 of 3 times, and without it crashed, 2 of 2, in turns. In
the product it would have to come after the person closes the mail, so in the add-in, for every mail whose text OutlookAI
had, and it holds Outlook up for 0.15 s each time. That is too much for a crash that takes nothing. Two other ways do not
work:

- The add-in's repair told of further down has no effect on this crash. The fourth one had it. The two hidden windows that
  were there belonged to Outlook itself: the one it keeps for a mail that is written, and the one for a mail that is read.
- Making the window anew as the last main window closes is too late. In the add-in's `Explorer.Close` Outlook has counted
  that window off already. It read address 0 in `GetInspector`, at `OUTLOOK.EXE+0x4A4484`, and died (1 of 1,
  `20270101-031338-unindexed-0811694820de`).

*The live tests keep away from it.* Until 2027-01-01 three of them each put both into one mail, in the same Outlook. Now
an Office object and a chart have a mail each (`OpenDraftDocument.PutIn`). In `20270101-050332-unindexed-c41fd9fe0338` the
classes with those tests passed and no window was counted off twice; with one of the two in each mail it came once in 72
mails, in all runs. Only the measurement of memory with objects (`LiveOutlookHandleGrowthTests`, which the tier leaves
out) still puts both into one mail, and its Outlook can crash as it ends.

*Not measured:* LTSC 2024. It has the same code and its dump the same count, but the recipe was not run there.

**Outlook can crash when it makes a reply in a window that was once drawn with a picture in it, LTSC 2021 and LTSC 2024
alike - found and kept away from 2026-12-31.** In `20261230-084408-unindexed-50a9d0f345b7` (`OutlookAI-Unindexed3` from
`CP-18B-OFFICE2021`, with the add-in, 241 tests) OUTLOOK.EXE crashed once, at `OUTLOOK.EXE+0x709BCB`, reading 0x40000,
while a plain-text mail got a reply to all with a signature and a file (`LivePlainTextDraftTests`). That test alone did
not bring it back, nor did 5,319 calls of the agent's loop in one Outlook (`20261230-112237-unindexed-853605b1985d`).

*The way it was found.* Windows can give every block of a program's memory a page of its own (page heap: `GlobalFlag`
0x02000000 and `PageHeapFlags` 3 under OUTLOOK.EXE's Image File Execution Options), so that a program that uses memory it
gave back stops there and then. With that on, and the classes that had run before the crash, Outlook stopped in three of
three runs at `mso.dll+0x1C2B07`, in `Reply()` each time. Breakpoints of the hunt's debugger at the entry of
`GetInspector`, `WordEditor`, `Close` and `Reply` then wrote down at each call what Word's window had in its list.

*What happens*, all of it inside Outlook and Word, with nothing of OutlookAI's on any stack:

* Outlook opens every mail that nobody sees in one hidden compose window, and `Reply()`, `ReplyAll()` and `Forward()` make
  their mail there too. After 66 closes it throws that window away and makes a new one at the next open.
* When Word draws that window it keeps a list of what it drew, and the background of the mail's page is in it when the mail
  has a picture. It draws the window while it makes it, and when it is shown. The background is freed when the mail is
  closed. The list is not made anew: it names freed memory for the rest of the window's life.
* Opening a mail in such a window does no harm. `Reply()` gives the window a view of the drawing, and when Outlook next has
  nothing to do Word draws by the old list: `mso.dll` asks whether the freed shape was deleted, and at other places sets bit
  0x40000 in it (+0x5E344E, +0xCCE7E3). Without page heap that memory is another object's by then, mostly without a trace.
  In the dump of 30 December the freed background is the block that had gone to a mail, with 0x40000 at the place where
  `mso.dll` keeps a shape's flags.

*What brings it about on LTSC 2021* - cells of four to eight minutes, page heap on, runs `20261231-062748`, `-065949`,
`-074959`, `-083647`, `-110403` and `-115223` on `OutlookAI-Unindexed3`:

| Before each reply | Stopped |
| --- | --- |
| `new_draft` and two `update_draft` calls, signature with a picture | in the 1st, 17th and 33rd round |
| the product's tools in any order | at the 10th call, twice |
| a draft whose linked picture was lost and put back | in the 16th and 17th round |
| the tests' own read of the signature engine, which shows the window | in the 1st or 2nd round, every time |
| a draft shown on the screen and closed again | not in 114 rounds, though the window kept the old list |
| one `update_draft`, or none | not in 316 and 585 rounds: the 66th close always fell on a new draft, which has no picture |

A reply that a person starts with Outlook's own button does not go through `Reply()`: 6 of 6 after such a window, no
crash.

*What the mail server does* (`KeptComposeWindow.Renew`, before every `Reply()`, `ReplyAll()` and `Forward()`; T1
`KeptComposeWindowTests` and `ComposeOnReopenedDraftTests`). It opens two empty plain-text mails at once, unseen, and
closes both without saving. The second needs a window of its own, Outlook throws the kept one away, and the reply gets a
window in which nothing was drawn. In one Outlook with page heap on, `20261231-123847-unindexed-894a12b44d73`: two
updates before each reply 60 rounds, the lost picture 59, the window shown before each reply while a person had a draft
of their own open 50, and 237 calls of the tools in any order, with no crash and no kept window at any of the 212
`Reply()` calls. Switched off in that same Outlook, the third reply crashed it. LTSC 2024 did the same in
`20261231-133328-indexed-3f67067b2742` (`OutlookAI-Indexed`, page heap on): 280 pairs of empty mails in a row, 136 calls
of the tools in any order and 21 rounds of two updates and a reply without a crash, and then, switched off in that same
Outlook, a crash at the first reply after the window was shown, at `mso.dll+0x2141F7`, on the same way through Word's
drawing. In all runs together 1,558 empty mails were opened and closed, and Outlook refused none. The measuring code is
commit 3f67067b, never merged. Ways that did not keep it away: one empty mail opened and closed before the reply, one
held open during it, and one resized to have it drawn.

*Three, when the kept window is still there after two* (since 2027-01-01). In an Outlook that counted two mails with an Office
object and a chart off twice, as the crash at its end above tells, two empty mails did nothing: Outlook destroyed the new
window and kept the old one. With three open it kept a new one, 4 of 4 times (`20270101-053525-unindexed-d868e64a4249` and
`20270101-054406-unindexed-06f55cffa984`, LTSC 2021). None of 18 replies in Outlooks with another count needed the three
(`20270101-050332-unindexed-c41fd9fe0338`).

*What it costs*, without page heap and with the add-in, 160 replies in turns with it and without it: a reply took 0.63 s
where it took 0.49 s on LTSC 2024 (`20261231-131736-indexed-3f67067b2742`) and 0.49 s for 0.39 s on LTSC 2021
(`20261231-132556-unindexed-3f67067b2742`), at the median; one that is then shown 0.96 s for 0.80 s and 1.11 s for 0.81
s.

*The live classes on the repaired product.* Those that had stopped Outlook LTSC 2021 in three of three runs passed three
times over with page heap on, and so did the drafts of an Outlook that shows no window: 96 tests, and no access violation
in Outlook (`20261231-133236-unindexed-b48b02b50dee`).

*What it left behind with the add-in - found and repaired 2026-12-31.* Outlook throws a window away only when nobody holds
it. With the add-in in Outlook LTSC 2021, 15 replies that were each shown and closed left 15 hidden mail windows, at about
18 USER objects, 8 GDI objects and 2 MB each, and none without the renewal (`20261231-202427-unindexed-288dcd4218ae`).
Later in the same Outlook some went again, which fits .NET collecting its garbage; that was not read. The add-in held them:
Office asks `Ribbon.GetAIAssistantPressed` whether the "AI Assistant" button is pressed, again and again, and each time hands
it the window in `control.Context`. The callback let go of neither. Now it lets go of both, and the button's own callback
does too. The same measurement with that, `20261231-204539-unindexed-c3025e7faaff`: 90 replies shown and closed, with and
without the renewal in turns, left no window. Outlook had one hidden mail window at the start and at the end, 393 to 419 GDI
objects and 333 to 335 USER objects throughout. T2 `LivePaneTests.RepliesThatWereShownAndClosed_LeaveNoWindowBehind` looks at
it in every tier with the add-in, and T1 `RibbonCallbackBindingTests` at the source. LTSC 2024 was not measured.

*Not known.* Whether the crash of LTSC 2024 at the start of this section is this one. It meets a pointer of 0x40000, the
bit `mso.dll` sets in the freed shape, and it needs a window that was shown and a signature, so it very likely is; its
dumps were not read for it. How often it comes in daily use: on LTSC 2021, without page heap, it came once in a whole
live tier, and not in 5,319 calls of the loop.

### 4.16 The VMs' folders - every testbed VM, 2026-11-30

**What changed.** All ten testbed VMs were moved with Hyper-V's `Move-VMStorage`, run elevated (it refuses
unelevated, even for a member of Hyper-V Administrators), one at a time and each under a lease, into one
folder per VM in the testbed's project folder: `E:\Hyper-V\OutlookAI\<VM>\`, with `Virtual Machines`,
`Snapshots` and `Virtual Hard Disks` in it and the VM's `<VM>.spec.json` beside them. Until then the
configurations and disks lay in the host's default folders, `E:\Hyper-V\VirtualMachines` and
`E:\Hyper-V\VirtualHardDisks`. The host's default folders now point at `E:\Hyper-V\_Unsorted`, which is
kept empty on purpose, so that a VM made without explicit paths stands out.

**Checked afterwards, against a record taken before the move:** every checkpoint's id, name and parent,
every setting and the time synchronisation of all ten are unchanged, and the disks and their chains read
unelevated. `Move-VMStorage` set every checkpoint's creation time to the moment of the move. That is
harmless: `Set-GuestClockFrozen.ps1 -Verify` reads the frozen instant from `Testbed/testbed.json`
(`frozenUnix`), and the scripts only print a checkpoint's creation time. The times before the move are in
`.work\hyperv-move-2026-11-30\before-checkpoints.tsv` of the main checkout.

**The scripts follow the layout.** `Testbed/host/New-TestbedVm.ps1` puts a new VM in a folder of its own in
the project folder - `New-VM -Path` makes its `Virtual Machines` folder, its disk goes in its
`Virtual Hard Disks` folder, its checkpoints and smart paging in the folder itself, its spec beside them -
and takes the project folder from the testbed VMs that exist (`-ProjectPath` when there are none).
`Testbed/host/New-TestbedClone.ps1` puts a clone in a folder of its own beside its source's, and stages
its export in the project folder's `_exports`. Neither asks the host for its default folders.
`Testbed/testbed.json` names the Exchange VM's disk where it is now.

### 4.17 Where the windows of OutlookAI's drafts open - the Outlook guests, 2026-12-21 (stream N3)

**Why this section exists.** On 2026-12-21 the maintainer, who runs release 3.1.0.325 on Office LTSC 2021
(16.0.14334), reported: *"when I use OutlookAI to draft an email and the agent is done drafting. I can see it in
the taskbar, but the position is off-screen. So I always have to do right click move to get it back on screen."*
Of the fix he wrote: *"I do not like these offscreen positions as it confuses the user when he presses on the icon
in the taskbar and nothing shows."* So no window of Outlook's that has a taskbar button may stand off the screen,
not even for a while.

**How it was measured.** `T2/LiveWindowPlaceMeasurementTests`, in the compose-surface collection, so it runs only in
a run that selects it alone. Each cell ends Outlook, puts back the two places Outlook keeps for its next windows -
`Frame` under `HKCU\Software\Microsoft\Office\16.0\Outlook\Message` and under `...\Office Explorer`, a 4-byte number
and a `WINDOWPLACEMENT` - starts Outlook with its window or leaves it to the server to start with none, and drives a
server over stdio through the calls an agent makes: this commit's, or release 3.1.0.325's, which
`Invoke-LiveTierOnGuest.ps1 -ReleasedServer v3.1.0.325` builds from its tag and stages beside the commit's (section 4c
of `Testbed/README.md`). After every call it waits 2.5 s and reads each of Outlook's frames (`rctrl_renwnd32`) from
outside, hidden ones too: its rectangle, show state, restored place and the monitor it lies on, judged by the monitors
Windows names and not by the corner; a WinEvent watch logs every show, hide and move while the call runs. A mail of
the person's own is a tagged draft opened by `Display()` from a client of the test's own - the call a double-click
makes, not a double-click. The guests have one monitor, 1024 x 768 at 100 %, and Office LTSC 2024
(16.0.17932.20996).

| # | Run | Guest | Server | What |
|---|---|---|---|---|
| 1 | `20261221-070755-indexed-abd837eb31bb` | `OutlookAI-Indexed` | the commit's, before the fix | Outlook with its window |
| 2 | `20261221-071557-indexed-bd26ef531148` | `OutlookAI-Indexed3` | release 3.1.0.325 | both kinds of Outlook, drafts shown and not |
| 3 | `20261221-072729-indexed-762cb367cca5` | `OutlookAI-Indexed` | the commit's, before the fix | Outlook with no window |
| 4 | `20261221-074546-indexed-3a5e5877314f` | `OutlookAI-Indexed3` | release 3.1.0.325; the commit's, before the fix | the ways back; Outlook minimized; Outlook with no window, drafts unshown (that cell ended at a race of the test's own, mended since) |
| 5 | `20261221-081243-unindexed-49ffa2d2015b` | `OutlookAI-Unindexed` | the fix, without the promotion's second bring-back | `LiveDraftWindowPlaceTests` with the draft, headless, show-me and update tests: 25 of 25 |
| 6 | `20261221-092758-indexed-163bead03bbe` | `OutlookAI-Indexed` | the fix | both kinds of Outlook, drafts shown and not (the two cells with no window stopped at an answer of update_draft's that the test did not retry, mended since) |
| 7 | `20261221-092801-unindexed-163bead03bbe` | `OutlookAI-Unindexed` | the fix | `LiveDraftWindowPlaceTests` with the draft, headless, show-me and update tests: 25 of 25 |
| 8 | `20261221-120611-indexed-1afeb5d7ce3e` | `OutlookAI-Indexed` | the fix | Outlook with no window, drafts shown and not, the test retrying what run 6 stopped at: 2 of 2 |

**What was found, on Office LTSC 2024.**

* **Outlook keeps the window of a closed mail and opens the next mail in it, where it stands.** A draft's window
  closed by its inspector's `Close`, shown or never shown, stays as a hidden frame; the next mail opened - by a tool
  or by the person - came up in one of those frames, at that frame's place, not at the place in the registry.
* **The editor's promotion parked them, and nothing moved them back.** Until the fix, `PromoteForWordEditor` moved
  every hidden frame of every OUTLOOK.EXE to (-32000,-32000), activated the draft's inspector, and hid what had
  shown. Release 3.1.0.325 promoted at every update_draft, master only in an Outlook with no window, once per Outlook
  process.
* **Release 3.1.0.325, Outlook with no window, the tools at their defaults:** the first new_draft opened its window
  shown at (-32000,-32000)-(-31232,-31481), on no monitor, in the taskbar and nowhere else; so did the update_draft
  that showed it again, and the next new_draft after Outlook was restarted.
* **Release 3.1.0.325, Outlook with its window, the drafts made with `display` off:** after update_draft the draft's
  hidden frame stood at (-32000,-32000). open_in_outlook showed it there, update_draft with `display` on showed it
  there, and a mail of the person's own opened in that frame there. With the drafts shown from the start everything
  stood at (78,78): a shown window was never parked. So an Outlook with its window open, and the draft left open, did
  not meet the fault on this Office.
* **Master's server before the fix, Outlook with no window:** the first new_draft shown opened at (-32000,-32000)
  too. `Activate()` showed the window at (25,25) for about 280 ms, the hide moved it to the corner and hid it, and
  `Display()` then showed it in the corner. Unshown, the draft's frame, the pin and a helper frame stayed hidden in
  the corner; open_in_outlook took another frame, at (26,26).
* **The place in the registry.** Closing an inspector that was never shown writes its place to `Message\Frame`, so
  closing a parked one stores the corner: the guest's own checkpoint held it there from earlier promotions. Outlook
  opened its next new window on the monitor all the same, at (25,25) to (52,52). `SetWindowPlacement` moves a
  placement that would leave a window entirely off every screen onto one (its documentation, read 2026-12-21), which
  fits that; whether Outlook LTSC 2021 sets its windows' places that way was not measured. Outlook's main window
  never stored the corner: (78,78) throughout, though the pin was parked.
* **Outlook with no window ends when the person closes its last window,** though OutlookAI holds it - known since
  2026-10-03 - and it does so also for update_draft with `display` on, on a draft whose window is open: the tool
  closes that window to revise the draft, Outlook ends, the window it shows again lives 200 to 550 ms and goes with
  the process, and the tool answers `displayed: true`. Seen in 5 of 5 such calls: release 3.1.0.325 twice, the
  commit before the fix once and the fix twice (runs 6 and 8). With the commit's server no Outlook ran when the
  windows were read 2.5 s later, and the next call met an Outlook starting; with the release's, a new Outlook
  already ran by then. Repaired on 2026-12-28: the open window is not closed any more (section 4.22).

**Ways back for a person, release 3.1.0.325.** On a draft that had opened at (-32000,-32000), with another
program in front, as a person meets it:

* **Its taskbar button.** In an Outlook with no window the draft has a button of its own; a click made the draft
  the active window, and it stayed at (-32000,-32000). In an Outlook with its window the button stands for both
  windows, so a click offers the two; picked, the draft was the active window, still in the corner.
* **Windows key + Left arrow**, the draft active: no move, in both kinds of Outlook. The keys came from the test,
  through `SendInput`, and no step showed the same keys snapping a window that stood on the monitor: this shows
  that they did not help here, not that Windows never snaps a window in the corner.
* **Windows key + Shift + Left arrow**, the draft active: no move. The guests have one monitor, so this shows only
  that the keys did not bring the window onto it; what they do with more than one monitor was not measured.
* **Escape**, sent after the keys to close whatever Windows had offered, closed the draft itself in 2 of 3 cells,
  and in an Outlook with no window that ended Outlook.
* **The next time.** The same draft shown again by update_draft opened in the corner again, and so did the next
  new draft. Only open_in_outlook, in an Outlook with no window, opened a draft on the monitor, in a new window at
  (25,25).
* **Outlook's own window minimized:** the first drafts opened on the monitor, at (78,78), as nothing had been
  parked yet; once the person had closed the draft, the next update_draft, which promotes and so parked the
  draft's closed window, showed it in the corner.

So none of the three brought the window back here, with keys the test sent on a guest with one monitor, and none
kept the next draft on the screen. The Move on the window's menu, which the maintainer uses, is what brings it
back; the test drives no menu, so that was not measured here.

**A mail the person opens after a promotion.** On master before the fix, in an Outlook with no window (1 trial),
the person's own mail opened in a new window on the monitor, at (78,78), and the parked windows stayed hidden in
the corner. With release 3.1.0.325 in an Outlook with its window, it opened in the draft's parked window, in the
corner. With the fix it opened in the promoted draft's own window, at (128,100), on the monitor (run 5).

**The fix (2026-12-21).** The promotion moves no window. It activates the draft's inspector and hides that one window
again where it showed - the draft's window as its inspector names it (`IOleWindow`), else what showed during the
activation - so a mail the person opens in that moment stays open. Every window OutlookAI opens for a person goes
through `OpenedWindows` (`McpServer/OutlookAI.Core/Com/OpenedWindows.cs`): the drafts the draft tools show, the item
open_in_outlook opens, and Outlook's main window for goto_folder and show_search_results. It first brings back every
frame of Outlook's that stands on no monitor, shown or hidden - an older version's parked frames, or a monitor since
unplugged - to the middle of the primary monitor, at its own size, and the same happens before a draft's editor is
had, on both routes, and once more after the promotion hid the draft's window, before the draft is closed: on an
Outlook that showed that window at a place kept from an older version's parking, the close would keep that place
again. Then it opens the window, looks every 50 ms for up to 500 ms until a new frame shows, and once more after
100 ms, and puts a frame that showed since then within reach when no person could take hold of its title bar:
120 pixels of its top 32, or all of a smaller window, on the free part of one monitor (`WindowPlaces`). A minimized
window is left alone - Windows keeps it at the same corner - and so is a window half off a screen that was not just
opened. It asks Windows alone, never Outlook's object model: a further reference to a draft's inspector is what the
crash of section 4.15 needs. Reads and moves are made per-monitor aware, so a scaled screen gives real pixels; the
guests' screens, at 100 %, do not show that. T1 `WindowPlacesTests` and `OpenedWindowsTests` pin the rules, and read
the sources: every `Display()` in Core goes through `OpenedWindows.Open`, one method in Core calls `SetWindowPos`, and
nothing in Core names a place far off the screen. `T2/LiveDraftWindowPlaceTests` holds Outlook to it.

**What could differ on Office LTSC 2021**, the maintainer's Office, which no guest runs (`Testbed/MEDIA.md`, "The
Office version gap"):

* The fault itself: that Outlook opens a mail in a frame it kept, where that frame stands, is measured on LTSC 2024
  only; his report fits it. The July probe on his Outlook (`Docs/research/q149-draft-text/probe-2026-07-31`) shows
  that Outlook 2021 reacts to a parked window: in 3 of 6 runs it cut the window's width from 2880 to 1440 pixels
  while it stood in the corner. A frame brought back keeps the size it has then.
* The fix asks Windows, not Outlook, for every place and every move, so it holds whichever Office draws the window.
  A frame Outlook kept is brought back before any window is opened, so a mail it opens in one shows on the monitor;
  a window Outlook makes anew is moved within reach once the call that showed it returns. Where 2021 puts a new
  window while the place it kept is in the corner, from an older version's parking, was not measured: LTSC 2024
  corrected such a place. If 2021 does not, that window could stand in the corner from its showing until the call
  returns, once: closed on the monitor, it gives Outlook a new place to keep. A mail the person opens himself in
  that state, with no call of OutlookAI's around it, would stay in the corner until he moves it: nothing watches
  Outlook between calls.
* The flash: on LTSC 2024 `Activate()` showed the window at its own place all along. On 2021 the corner may have kept
  that moment off the screen, at the price of a taskbar button on no monitor; the window now shows for that moment
  where Outlook keeps it, once per start of an Outlook with no window. The other half of Q223 is about that moment.
* Whether an Outlook with no window ends when its last window closes: on his workstation the coordinator found
  Outlook running with no window shown and four hidden mail windows, so there it did not end, at least once.

**The fix, measured.** `T2/LiveDraftWindowPlaceTests`, in the lifecycle collection, drives the product the way an
agent and a person do. In an Outlook with its window it moves Outlook's hidden windows where release 3.1.0.325 left
them before each call, and once the draft's own open window; in an Outlook with no window it makes the promotion,
opens the person's own mail right after it, lets the person's close of the last window end Outlook and the next
draft start it again. A watch fails the test on any window of Outlook's shown on no monitor, also for a moment. Since
2026-12-28 the first draft in an Outlook with no window loads Word unseen in place of the promotion (section 4.22).

* Run 5, the fix without the promotion's second bring-back, which on LTSC 2024 finds nothing to move, so that T1
  pins only its order: every window the test had moved off came back to (128,100)-(896,619), the middle of the guest's
  work area, before the call that could use it; open_in_outlook opened the draft whose open window the test had
  moved off, at (128,100); a draft shown while Outlook's own windows were minimized opened at (128,100), and those
  stayed minimized; the person's own mail right after the promotion opened at (128,100). No window of Outlook's
  showed on no monitor at any step, and the draft, headless, show-me and update tests passed beside it.
* Run 6, the measurement on the fix, with the place Outlook keeps for its next mail window put back in the corner at
  each cell's start: in an Outlook with its window, drafts shown and not, every window of Outlook's stood on the
  monitor after every call, between (26,26) and (156,156), and from the first draft on, the place in the registry
  stood on the monitor too. In an Outlook with no window the first new_draft showed at (25,25), the promotion left
  the draft's window hidden at (25,25), the person's own mail opened at (130,130) and open_in_outlook at (155,155).
  Both of those cells then stopped at the call after Outlook had ended, by the update of the open draft or by the
  person's close: update_draft answered that Outlook was starting inside a failure whose outcome it calls unknown,
  where list_accounts answers `OutlookStarting`, and the test retried only `OutlookStarting`. It retries both since
  (run 8); the product's answer is not changed here.
* Run 7, the fix as it stands, the tests of run 5: 25 of 25, with the same places. In the Outlook with no window the
  promotion left the draft's window hidden at (128,100), on the monitor, and every draft after it opened on the
  monitor, also in the Outlook started again after the person's close had ended it.
* Run 8, the measurement's two cells with no window again, the test now asking again where update_draft said that
  Outlook was starting: 2 of 2. Every window of Outlook's stood on the monitor at every reading, between (25,25) and
  (155,155), also in each Outlook started again after the update of the open draft or the person's close had ended
  the one before; the promotion hid the draft's window at (25,25). Outlook's own window, which the person started
  at the end, came up maximized on the monitor.

**The promotion's one new call did not crash Outlook in 100 cold starts.** To find the draft's window the promotion
now asks the inspector it already holds for one more interface, `IOleWindow`, and a further reference to an
inspector is what the crash of section 4.15 needs. So it was hunted as the 100 cold starts of 2026-11-20 were, with
the same switches: `-HuntVariant ColdStarts`, one leg of up to 95 minutes, the checkpoint's add-in, no signature.
Run `20261221-144907-indexed-b0e81c533378` (`OutlookAI-Indexed`, `CP-24C-FROZEN-CLOCK`, at 58487c6) made 100 starts
in 49 minutes, each a new OUTLOOK.EXE with `-Embedding` and no window shown. In each the product promoted its
reply, that process's first draft (100 of 100), and made the forward after it through the direct route (100 of
100): 200 drafts, none failed, every one deleted, and after each start's drafts no window of Outlook's showed (100
of 100). The debugger was on all 104 OUTLOOK.EXE of the run: the 100 starts, the run's windowed Outlook before
them, the windowed one the leg ends with, and two that lived under half a second. None had an access violation and
none was dumped; the 103 that ended exited with 0, and the last still ran when the debugger let go. Outlook
answered in a median 1.9 s; the promoted reply took a median 20.6 s and the forward 0.4 s. As in November, none in
100 puts the rate under about 3 in 100 starts (95 %), and it does not rule out a risk as small as the loops', one
crash in 47 to 291 promoted drafts. Not run again: the 251 starts of 2026-12-16 with the signature and the tested
add-in. Whether Outlook answered the new call with the window in these 100 was not recorded; on the same Outlook,
Q149's cell W4 found an inspector's window through `IOleWindow` in 40 of 40 (`Docs/research/q149-draft-text/results`,
2026-11-17). Office LTSC 2021 has never been hunted this way.

### 4.18 What Outlook keeps of every reply, forward and compose - the Outlook test guests, 2026-12-21 (stream H)

**Why this section exists.** The hunt of 2026-12-16 (4.15, its Handles bullet) saw OUTLOOK.EXE gain 12 to 17 handles
with every drafting call, with no plateau, while the calls slowed down from leg to leg. Question 256 (a), decided by
the maintainer on 2026-12-21: measure the growth per tool on the test guests, with and without the add-in, and fix
it if OutlookAI causes it. OutlookAI does not cause it: Outlook keeps the handles itself, whoever makes the calls,
so nothing in OutlookAI was changed.

**How it was read.** `T2/ProcessHandleCensus.cs` reads Outlook's handle table from the test process with Windows'
own calls: `NtQueryInformationProcess` (`ProcessHandleInformation`) for each handle's value and type,
`NtQueryObject` (`ObjectTypesInformation`) for the types' names, and `GetGuiResources` for the GDI and USER objects.
A name is read from a duplicate of the handle by `NtQueryObject` (`ObjectNameInformation`), on a thread of its own
with a time limit of 300 ms, because that call can wait for ever on a pipe, and it is folded before it is written: a
GUID, a user's folder, a SID, a long hex number and every digit. `T1/ProcessHandleCensusTests` pins the parsing, the
fold and the time limit on the test process's own handles. `T2/LiveOutlookHandleGrowthTests` reads Outlook before
and after 10 to 1,000 calls of one kind, two seconds after the last call and two garbage collections of the test
process, in an Outlook of its own for each test, so the growth over the count is what one call leaves behind. Its
legs: every plain Outlook call alone, made by test code that lets go of each reference at once; every tool of the
real server alone, over stdio, then the server and its COM host ended and Outlook read ten seconds and four minutes
later; every way to open a mail; the calls that grow, and every tool that shows no window, in an Outlook started by
COM without a window, as OutlookAI's server starts one when no Outlook runs; and how fast the same calls are before
and after 10,000 more events. An Outlook without a window ends at the close of an inspector (Q149's cell L2, 10 of
10 on each guest), so those legs hold the lifetime pin the product makes in one, an Explorer never displayed
(`ComposeSurface.TryPinProcess`), and the product then makes none of its own. The tests run only in a run that
selects the compose collection alone. `Invoke-LiveTierOnGuest.ps1 -WithoutAddIn`, until now the hunt's
`-HuntWithoutAddIn`, turns OutlookAI's add-in off for any run on an Outlook guest.

**What grows is events, left by a few kinds of Outlook call.** Events a call, in an Outlook with a window. With the
add-in - the build the guest's frozen checkpoint holds, not this branch's - in
`20261221-074024-unindexed-d15cfe3c8fbb` (`OutlookAI-Unindexed`) and `20261221-074023-indexed-d15cfe3c8fbb`
(`OutlookAI-Indexed`); without it in `20261221-082327-unindexed-b5c424a84ef1` (`OutlookAI-Unindexed`, `ADDIN-OFF`,
every leg's first line reading the add-in "not connected"); 10 to 30 calls each:

| Call | With the add-in | Without it |
|---|---|---|
| `Reply()` or `Forward()`, the result released unsaved | 3.85 to 4.10 | 3.90, 4.05 |
| `Reply()` or `Forward()`, saved | 4.00 to 4.10 | 3.90, 4.00 |
| `GetInspector` on a saved draft, `Close(olDiscard)` | 4.40, 4.40 | 4.10 |
| the same with `ModifiedFormPages.Add("Message")` | 7.05, 7.10 | 8.30 |
| the same and Word's editor read | 8.00, 8.00 | 7.80 |
| the same, a line written in Word, `Close(olSave)` | 8.00, 8.00 | 8.05 |
| `Display()`, `Close(olDiscard)` | 4.50, 4.30 | 4.20 |
| `GetConversation` and its table | 1.30, 1.15 | 1.30 |
| `reply_draft`, `replyall_draft`, `forward_draft` | 11.90 to 12.15 | 12.00 to 12.65 |
| `new_draft` | 7.25, 7.80 | 8.60 |
| `update_draft` of the text | 8.20, 8.00 | 8.10 |
| `reply_draft` naming a signature | 13.25, 13.25 | 13.45 |
| `reply_draft` shown, its window closed | 17.20, 17.30 | 16.40 |
| `open_in_outlook`, its window closed | 3.10, 3.00 | 3.10 |
| `thread` | 0.93, 0.83 | 0.60 |

Under 0.4 a call, with the add-in and without, in all but two readings - `list_folders` at 0.80 once without the
add-in and 0.30 or less in the four runs with it, and a search of one folder through Outlook at 0.50 once, in
`20261221-111108-indexed-b309c46ccfb9`, and 0.20 or less in the other four: opening a mail by its EntryID, with or
without its store, held or not, 1,000 times at 1 to 3 ms each and no slope
(`20261221-075913-unindexed-0bc458fb18e7`, `OutlookAI-Unindexed3`); reading its subject, body, HTML, recipients,
folder or a property; a table; ten items; `CreateItem`, saved or not; opening or saving a saved reply;
`GetFolderFromID`, `GetStoreFromID`, `Find` and `Restrict`; deleting a draft by the tested helper; and the tools
`outlook_health`, `list_accounts`, `list_folders`, `find_folder`, `search` three ways, `read` of mails and of
drafts, `list_signatures`, `update_draft` of the importance alone, `discard_draft` and `move_mail`. Test code that
walked every store and its top folders left 2.2 to 2.5 events a walk on `OutlookAI-Unindexed`, with the add-in and
without, and 0 to 0.6 on `OutlookAI-Indexed`; that was not taken further. The draft tools are the sums of their
calls: a reply or forward is `Reply()` or `Forward()`, about 4, and a compose in an inspector that is never shown,
about 8; `new_draft` and `update_draft` are the compose alone. Naming a signature adds one: an object of `mso.dll`
that the dumps of 4.15 hold one event in per signature. `20261221-085357-indexed-aa54f770852a` (`OutlookAI-Indexed`)
took the compose apart: an inspector leaves about 4 whether Word's editor is read or not - 4.00 with the editor and
no form page - and the form page adds the other 3 to 4; a saved reply's HTML rewritten and saved with no inspector
leaves 0.10, and a new mail with an HTML body 0.00; and closing a reply nobody saved, discarding, gives nothing
back, 3.90 a call. Beside the events, files grew 0.2 to 0.5 a reply or forward - Word's `~WRS{guid}.tmp` in
`INetCache\Content.Word` - and a draft naming a signature added 1.0 to 1.2 registry keys and 0.55 to 0.75 ETW
registrations, with the add-in and without. A shown draft also added handles of other types, mostly sections,
composition objects and registry keys: 7.3 to 7.5 a shown `reply_draft` with the add-in and 5.3 without it, and 5.0
to 5.5 a draft displayed by test code with the add-in and 2.65 without it; some of its sections and composition
objects came back during the calls after it. Every other type stayed flat.

**Outlook keeps them, whoever makes the calls.**

* Ending the server and its COM host gave back nothing. Events above the leg's first reading before, ten seconds
  after and four idle minutes after: 1,623, 1,623 and 1,604 on `OutlookAI-Unindexed`; 1,653, 1,647 and 1,632 on
  `OutlookAI-Indexed`; 1,643, 1,642 and 1,615 there again in `20261221-085357-indexed-aa54f770852a`, and 1,642,
  1,642 and 1,623 in `20261221-111108-indexed-b309c46ccfb9`; and 1,691, 1,691 and 1,657 without the add-in.
* Test code that is not OutlookAI's, letting go of each reference at once, leaves the same 4 a `Reply()` and 8 a
  compose as the product's tools. When it then let go of Outlook altogether, Outlook held 4,017 handles just before
  and 4,017 just after (`20261221-085357-indexed-aa54f770852a`).
* Without OutlookAI's add-in every call leaves the same, within 1.4 a call.
* The crash dumps of 4.15 name the holder: objects of `OLMAPI32.DLL`, Outlook's own MAPI, each with two events - its
  own and one in an object of `OUTLOOK.EXE` - in one list that keeps every one that was closed. The dumps after 22
  to 271 cycles of the hunt (a reply, its update and a forward, each read again at once) held exactly 22 more of
  them, 44 events, a cycle. Nothing of another process points at them. Microsoft publishes no symbols for this build
  of `OLMAPI32.DLL` (the symbol server answers 404), so the objects stay unnamed.
* Four idle minutes gave back 1.2 to 2.0 % of them.

**Without a window**, in an Outlook started by COM and held up by the pin, as OutlookAI's server starts one when no
Outlook runs: every way to open a mail left nothing but one, `GetItemFromID` and then `Close(olDiscard)` on the
item, which left 2.13 a call where an Outlook with a window kept 0.10 (`20261221-075913-unindexed-0bc458fb18e7`,
`OutlookAI-Unindexed3`). The calls that grow left what they leave with a window in
`20261221-092042-unindexed-2c474796323e` (`OutlookAI-Unindexed`, the add-in connected): `Reply()` 4.10 and
`Forward()` 3.80 released unsaved, an inspector closed discarding 4.60 and with its form page 6.85, the HTML rewrite
none - but a reply saved left 6.55, 2.5 more than with a window, which was not taken apart. On `OutlookAI-Indexed`,
in `20261221-111108-indexed-b309c46ccfb9`, the same calls left 4.00, 4.00, 4.85, 7.45, none and 6.70. Every tool
that shows no window left there what it leaves with one: `reply_draft` 12.25, `replyall_draft` 12.10,
`forward_draft` 12.00, `new_draft` 7.70, `update_draft` of the text 8.00, a reply naming a signature 13.25, and
under 0.4 a call the rest but two - a search of one folder through Outlook, 1.40 a call (at most 0.50 with a
window), and `move_mail`, 0.60 (0.00 to 0.35). Ending the server gave back nothing there either: 1,696, 1,695 and
1,659 events above the leg's first reading before, ten seconds after and four idle minutes after.

**What it costs: the calls that leave events get slower as the events grow, and a call that leaves none does not.**
Measured in one leg in each of `20261221-085357-indexed-aa54f770852a` and `20261221-111108-indexed-b309c46ccfb9`
(`OutlookAI-Indexed`, a host shared with other runs): 2,500 replies nobody saved left 3.95 to 4.01 events each,
10,000 in all, and took 50, 43, 51, 50 and 72 ms a call in five parts of 500 in the first run and 34, 30, 36, 48 and
45 in the second. Across them a saved reply went from 44 to 87 ms and from 39 to 75 ms. A write that leaves nothing,
a saved reply's HTML rewritten and saved, took 9 to 11 ms in three rounds half a minute apart with nothing growing
and 9 to 13 ms after each part of 500 (the second run alone), and reading a mail's HTML took 2 to 4 ms before and
after. An inspector with its form page went from 376 to 266 ms in the first run and from 196 to 373 ms in the
second, so it says nothing either way. Every saved reply also joins its source's conversation, which was not held
still. Fitted from the hunt's hour-long run (`20261216-012636-indexed-13c229da7e7a`, 44 stretches of 100 drafts in
one Outlook): a draft took 427 ms plus 9.5 ms for every 1,000 handles, from 474 ms at 5,000 handles to 1,000 ms at
60,000, and private bytes rose by about 24 KB a call - time against handles, with everything else that grew in that
hour beside them. The hunt's own numbers follow from the table: a reply and a forward naming the signature and the
update between them come to 12.3 handles a call, where the hunt measured 12.3 to 12.6. Its 18.5 a call with each
draft read directly after were not taken apart by type: that read is an inspector and Word's editor without the form
page, and its layout walked, and the plain leg's inspector with Word's editor leaves 4.00, about 4 of the 6 more.
Outlook gives everything back when it ends: when the user exits it, when Windows restarts, and, without a window,
when the last OutlookAI session ends and closes the product's pin (Q118 (a)).

**What a draft with the AI pane leaves of Outlook's window objects** (2026-12-29, `TwoHundredDraftsShownAndClosed`).
Windows allows a program 10,000 GDI and 10,000 USER objects. 200 drafts, each shown for two seconds and closed, in one
Outlook on an unindexed guest, commit `dc8cc084`:

| 200 drafts | GDI | USER | Ten idle minutes later | Windows, hidden ones and children included |
|---|---|---|---|---|
| With the add-in, its pane in all 200 (`20261229-032749-unindexed-acece15d5499`) | 371 to 812 | 354 to 409 | GDI 812, USER 397 | 235 to 289 |
| Without the add-in (`20261229-033241-unindexed-acece15d5499`) | 362 to 365 | 348 to 347 | GDI 365, USER 333 | 230 to 230 |

Without the add-in Outlook's GDI count climbs by one a draft and drops back after some 60 drafts, so the 20 drafts of
2026-12-21, which left 6.7 GDI and 21.8 USER objects each, were too few to judge by. With it about 2.2 GDI and 0.3 USER
objects a draft stay. The windows among them are three sets of a compose window's own, all of Outlook's classes; none is
the pane's. What the GDI objects are was not measured. At that rate, if it holds, one run of Outlook reaches the limit
after some 4,400 drafts shown, and nobody comes near that, so nothing was repaired. Disposing the pane's control in
`ThisAddIn.RemovePaneForWindow` was looked at and left out: `Control.Dispose` of the .NET Framework does not free a
control's font, which waits for a garbage collection (read in its code, not measured).

**What drafts with objects leave of Outlook's memory** (2026-12-30, `LiveOutlookHandleGrowthTests.Objects.cs`, Office
LTSC 2024, with the add-in). Windows had written a report about OUTLOOK.EXE's memory, `RADAR_PRE_LEAK_64`, in six live
runs of 29 and 30 December, each time during or just after the tests that put Office objects and charts into drafts.
So one draft of three lines and one with an Office object, a chart, two pictures and a floating text box beside them
were changed over and over in one Outlook, and Outlook read after every round:

| 30 rounds each, one kind after the other | Private MB before > after, in four runs | KB a round over the last 20 |
|---|---|---|
| `update_draft`, text alone | 195.1 > 167.6, 177.6 > 170.5, 177.0 > 169.1, 192.8 > 179.5 | -36, -14, -44, -143 |
| `update_draft`, with objects | 167.6 > 169.4, 170.5 > 170.4, 169.1 > 169.3, 179.5 > 181.2 | 12, -9, -6, -3 |
| By hand in Word's editor, text alone | 169.4 > 171.1, 170.4 > 169.3, 169.3 > 170.7, 181.2 > 183.8 | -8, 94, -97, 37 |
| By hand in Word's editor, with objects | 171.1 > 170.5, 169.3 > 172.5, 170.7 > 171.6, 183.8 > 184.0 | -71, 1, -73, 46 |
| The window opened and closed, text alone | 170.5 > 175.1, 172.5 > 174.2, 171.6 > 172.5, 184.0 > 185.0 | 162, 37, 109, -74 |
| The window opened and closed, with objects | 174.8 > 177.7, 174.2 > 178.9, 172.5 > 181.2, 184.6 > 188.1 | 9, -76, 87, -62 |
| The pane's edit in the window, text alone | 175.8 > 197.6, 175.4 > 197.6, 176.2 > 195.3, 186.3 > 195.0 | 235, 228, 220, 4 |
| The pane's edit in the window, with objects | 196.5 > 190.4, 196.9 > 191.7, 194.5 > 194.4, 193.9 > 194.5 | 9, 58, 174, 136 |

The runs are `20261230-054615-indexed-d6fd884d2c6e`, `20261230-061246-indexed-e79d62c6ed97`,
`20261230-065047-indexed-6a2e359356a9` and `20261230-072418-indexed-eda332d26021`; the last is the test as it is kept,
and the first three ended in the rounds told of below. **It levels off, and a draft with objects takes no more than one
with text alone.** The pane's first ten edits took 8 to 18 MB, and the 30 with objects after them ended within 1 MB of
where they began, or below it. After all 240 rounds of the last run Outlook had 176.4 MB one idle minute later, 176.2
after five, and 176.2 after the mail server had ended, against 197.5 before the first. Handles grew by 1 to 7 a round
where OutlookAI made the change and by 5 to 11 by hand, not taken apart by type. So nothing was repaired.

**With the Office object and the chart made anew in every round**, which starts Excel and is what those tests do
(`ObjectsPutInAnew_RoundAfterRound_WithThePanesEditAndWithout`, `20261230-072935-indexed-eda332d26021`), it levels off
too. Four times 15 rounds, the draft closed without saving after each: 176.3 > 176.6 MB with no edit, 173.7 > 186.1
with the pane's edit, 185.7 > 180.8 with no edit again and 180.8 > 183.1 with the pane's edit again, 194.6 at most, and
one idle minute later 172.3 against 178.9 before the first. What stays is some 8 GDI objects a round, 396 > 856 over
all of them. An edit makes no difference to that, so it is Office's own price of a new chart and object, and Windows'
10,000 would be reached after some 1,200 of them in one run of Outlook.

**Outlook crashed twice in Office's own `chart.dll`** during the first two runs, both times after a draft with a chart
just made was closed without saving: at +0x13DC4A, while the chart of the round before still talked to Excel, and at
+0x3B757, when Excel called back into a chart that was gone. Neither stack holds a line of OutlookAI or of .NET, and
the first came before any edit of such a draft. In a count of its own, with four seconds between the rounds, none of
128 such drafts without an edit crashed Outlook and none of 125 with the pane's edit
(`20261230-065108-indexed-6a2e359356a9`), nor did the 61 of the paragraph above, where the test closes the chart's sheet
as a person does. The third run ended because closing that sheet can fail when Excel ends first. Another came on
2026-12-31, on Office LTSC 2021, while a chart was being put into the seventh such mail of a run: `chart.dll+0x1313FA`,
writing at address 0x220 (`20261231-192159-unindexed-baccaa798501`). Its stack was not read further.

**What the reports of Windows say.** They came at 20:07:25, 20:17:25 and 20:32:25 on the indexed guests and at
17:19:12, 17:24:12 and 17:24:12 on the unindexed ones. Each kind of guest starts every run at the same clock, and on
each the reports lie whole steps of five minutes apart. So the moment is that of a timer of Windows, and does not name
the test that ran. What sets a report off was not found in anything Microsoft publishes (searched 2026-12-30), and what
Outlook held in those six runs was not read. No report came in the runs of this measurement, with Outlook at 167 to
210 MB, nor in the 50 minutes of drafts with a new chart.

**What OutlookAI could do**, each with its price. Chosen on the maintainer's behalf on 2026-12-28: leave it. One
run of Outlook would need some 4,500 drafts before a draft takes half a second longer, and Outlook gives everything
back when it ends:

* Leave it. Nothing to build; Outlook keeps about 12 handles a reply or forward and 8 a compose until it ends.
* End an idle Outlook without a window that OutlookAI's pin holds, once its handles pass a bound, so that the next
  call starts it again. Each time a cold start - 3.7 s to `CreateObject` and 4.4 s to a full bind, the one timed in
  `Docs/magic-numbers.md` - and the one promotion of a new Outlook's first draft, which showed the compose window
  for 130 to 646 ms and took the foreground (Q149's L1 and L1c); and every start by COM is one more chance at the
  start-up race of the hang of 2026-11-15, which Q175 (a) narrows and cannot close.
* Compose drafts without an inspector, by the HTML splice the product keeps as its fallback (`ComposeByHtmlSplice`).
  A reply would leave about 4 instead of 12, and `new_draft` and `update_draft` about none instead of 8 - an
  estimate from plain test code, where a saved reply's HTML rewritten leaves 0.10 - but the splice carries no
  signature, and no HTML-only draft looked like today's (Q149 (d)), which is why Q208 B kept Word; Q223's research
  into drafts written without Outlook's editor covers the same ground.
* Make replies and forwards with `CreateItem` instead of `Reply()` and `Forward()`: a third less, and OutlookAI then
  doing what Outlook does in a reply - its recipients, subject, quoted text and conversation.

### 4.19 The released version updating itself to a release candidate - the unindexed Outlook guests, 2026-12-28 (stream V)

**Why this section exists.** Every installed copy reaches a release through its own updater, and that updater is the
LAST release's: no test of today's code runs it. The clean-machine test of August 2026 got as far as the download, and
three things had never been seen: the update installing itself after Outlook closes, the OutlookAI group with its
Settings button on the Home tab right after that, and one request from the pane going to the end on an installed copy.

**One call shows all three on a release candidate, and what goes wrong around them:**

    pwsh -File Tools/Publish-Release.ps1 -VersionBump X.Y.Z          # the dry run: builds and signs the candidate
    pwsh -File Testbed/host/Invoke-ReleaseRehearsal.ps1 -Candidate .work\release\v<version>\OutlookAI-v<version>.exe -Execute

About 40 minutes on the guest, and it waits its turn before that. Exit 0 is PASS. `summary.txt` in
`.work\release-rehearsals\<run>\` says every check, and each case's folder there holds numbered pictures of its steps:
**look at them**, because a check sees only what it was written for - the pane that was cut off at its right edge was
found by a person's look at two pictures. The candidate a release then publishes is built again from the same commit, so
it is the same code under another signature.

**Its cases**, each on the restored guest (`-Cases` takes some of them):

| Case | What happens | What has to hold |
|---|---|---|
| `Update` | the released version installed, started, closed; it updates itself; then the new version, its uninstall and an install after that | the table below |
| `BrokenUninstall` | after the update, an uninstall ended by force while the settings have their other name, then the candidate's setup | every setting is back under its own name |
| `FreshInstall` | the candidate double-clicked on a PC that never had OutlookAI and has no AI app, and its uninstall | Settings and the pane say what is not on this PC; the uninstall keeps the settings and takes the rest |
| `AbortedUpdate` | an update that finds a file of OutlookAI's in use, taken up again at the next Outlook start, and refused there by a mail server that runs as administrator; a setup by hand with Outlook open and such a file in use; one cancelled and one ended by force while it writes, then Outlook, which starts without OutlookAI, and the setup run again by hand; an update that is refused twice with nobody at the PC; an Outlook opened while OutlookAI's folder is empty; an uninstall with Outlook open, and one beside a mail server that runs as administrator | a setup that does not finish leaves the version that was there, file for file, but one ended by force, after which the next setup makes OutlookAI whole; the second refusal names what is in the way, and its message ends by itself after five minutes, after which mail works again; an Outlook opened while there is no whole OutlookAI asks nothing, and the next one has it; an uninstall leaves nothing of the program, or has Windows delete at the next sign-in what still runs, and says so |
| `RuntimeRefused` | the update while Microsoft's .NET runtime cannot be had; after that it can, and Outlook is started again | setup ends; Settings names the missing runtime; the next start brings it, and the mail server works with nobody doing anything |
| `RuntimeStalls` | the same, while the download stops half-way with its connection open, and Outlook is opened meanwhile | Outlook opens; setup ends within its own limit; that Outlook starts OutlookAI once setup is done, without being closed; then as above |

Two more run only when they are named. `-Cases PaneOnly`: the candidate installed at once, and the pane alone at every
scale, in seven minutes, for a second look at the pane. `-Cases NoCertificate`: the candidate on a PC that never had
OutlookAI, with its certificate taken out of the trusted publishers before Outlook first starts, for what setup says when
it could not put it there.

**The practice cases**, for what the cases above do not reach (2026-12-29). They run only when they are named, together
in about 90 minutes, and two of them need a second installer, of a version after the candidate, which its own updater then
finds:

    pwsh -File Testbed/host/Invoke-ReleaseRehearsal.ps1 -Candidate <the candidate> -Next <a later one> -Cases OpenChat,NextUpdate,BusyPc,OtherPc -LimitMinutes 160 -Execute

| Case | What happens | What it showed |
|---|---|---|
| `OpenChat` | the released version updates itself to the candidate while a chat of Claude Code stands open in a terminal and one as its VS Code extension runs it; each is asked about mail before, and again after | setup ends the mail server of every open chat and leaves none. Claude Code as VS Code runs it reads mail at the next question. In a terminal it answers "No such tool available ... has disconnected", in its own words, until `/mcp reconnect outlookai`, which takes 2 s |
| `NextUpdate` | the candidate updates itself to `-Next`, with Codex' two ways of a chat open as well: on an older .NET runtime, which is replaced; once refused for a file in use, and taken up again from the installer that left; then a chat that is asked and one that is opened while setup has the folder empty, a mail server started every two seconds during an update, and the installer double-clicked twice | the update to the later version: 26 s, 57 settings values and none lost, one runtime afterwards, the new one; the refused update taken up again without a second download. A chat in Codex, in a terminal and in its app server, gets "Transport closed" at every question until a new chat is started in the same window or app. A chat of Claude Code that is asked, or opened, while the folder is empty has no mail, and had none yet 1 to 4 s after setup had ended; Claude Code did not try again after the start that had failed, so it takes a new chat. A mail server started every two seconds does an update no harm (11 starts, one found no program). The second of two setups says that the first is running, and goes on after it. The first start of the new mail server took up to 19 s on the guest, against 2 to 3 s for later ones, and Claude Code waits 30 |
| `BusyPc` | the same two versions: the updater's download on a full disk; setup double-clicked over an Outlook with two mails being written, with OutlookAI Settings open, with a window of its own that waits for an answer, and one that runs as administrator; setup on a disk that is full, that fills up while it copies, and that has no room for the runtime | setup goes over an open Outlook without a question, whatever is open in it, and that Outlook goes on with the version before; setup's page says so, what was typed in the mails is still there, and no second setup follows when Outlook is closed. With less than 64 MB free setup says so, goes on once there is room, and changes nothing on Cancel; the mail server goes on answering meanwhile. Without room for the runtime it says that, and leaves no half of one. A disk that stops a write half-way was not to be had by filling it: with 20 MB free by Windows' own count the updater's 49 MB came down and installed, and with 1 MB free setup wrote its 22 MB |
| `OtherPc` | the candidate on a PC that has .NET 11 for every user, and then for a Windows user whose folder is called `o'practice` | setup brings its own runtime all the same, and an uninstall leaves the PC's alone. In the folder with the apostrophe setup, both AI apps' entries, the mail server, an update, Outlook with OutlookAI Settings and an uninstall work, and Claude Code starts the mail server from there |

The chats are the real programs, never logged in and with no network. They ask `guest/OpenChat.cs` on the guest for what
the model says, and it says only "call the mail tool" and what the tool answered: so everything in them is real but the
model's words. Codex runs with `--no-daemon`: it keeps the chats of a terminal in a background server that only an
installed Codex has, and the guest has a copy of its program.

**The case `Update`**, a phase at a time (`guest/Measure-ReleaseRehearsal.ps1`):

| Phase | What happens | What has to hold |
|---|---|---|
| Prepare | the add-in of the checkpoint taken out with every trace of it, and the .NET the new server could find machine-wide; a server on the guest that answers for GitHub and Microsoft; Claude Code and Codex, never logged in, each with another program's server; the copy of Claude Code's configuration that 3.1.0.325 makes when it changes that file | OutlookAI was never here; the clock held (4.5c) |
| Install | the installer of the latest release, as GitHub publishes it, double-clicked | that version is installed |
| FirstStart | Outlook as a person starts it, VSTO's question answered with Install; a tuning choice made | it polls, downloads the candidate and accepts it; its pane says "ready - installs on close" |
| Update | an agent's mail server connected to Outlook, then Outlook's window closed with its X | Outlook ends; setup starts by itself, asks nothing and ends; the new version, its .NET runtime and VSTO's trust are there; the program files of the version before it, the folder they waited in and the five values it noted for itself are gone; every setting is as it was; the old mail server is gone; Claude Code and Codex hold the new entry and keep what is not OutlookAI's; the copy of Claude Code's configuration is gone, or still there where Claude Code is switched off (question 289 (a)) |
| SecondStart | Outlook again; the Settings button; the Updates and AI apps pages; Claude Code's switch off and on, and once with the window closed right after the click | nothing asked; the group on the Home tab; one poll, no download; the switch takes the entry out and puts it back; the new mail server answers |
| Pane | a new mail, an instruction typed, "Draft new email"; the pane dragged wider and narrower | the stand-in's answer is in the draft; the pane's parts stand inside it; Outlook ends, and no second setup starts |
| QuickPane | Outlook started and the pane asked at once, with the real Claude Code, not logged in | the request ends with its reason, to be read on screen to its last words; the start's pass over the AI apps and the request leave their settings whole |
| Scaled | the pane at 125, 150 and 200 %, asked with the real Claude Code, not logged in; then the mail's window made so low that the pane scrolls | the same as at 100 %; the error stands there to its last words, also scrolled down |
| Uninstall | the uninstaller, with RegisterAI's file held as a running program's is until it says that it waits | every setting stays but setup's own, with the audit log, signature backups and saved attachments; nothing else is left, a copy of a changed contact neither; OutlookAI's entries in the AI apps go, the others stay |
| InstallAgain | the candidate's own setup, double-clicked | the prompt and the choices from before the uninstall are in use |

**Where it differs from a person's PC**, and so what it does not prove:

* GitHub and Microsoft are a loopback server. Four names stand in the guest's hosts file, and a certificate that only
  that guest trusts names them; the answer is GitHub's own for the latest release, with the candidate's tag, name, size,
  notes and digest in it. So the installed version is unchanged and runs its own code, but proxies, GitHub's rate limit
  and a slow line are not in it.
* The clock is the frozen one of October 2026 (4.5b), so the candidate's signature is read with that date. Its root is
  trusted on no machine but the maintainer's; the updater accepts exactly that result, with the pinned certificate.
* The guest is not a new Windows: the VSTO runtime and the .NET SDKs were on it before. Its .NET 11 is moved aside in
  Prepare, so the server can only run on the runtime setup puts in `%LOCALAPPDATA%\OutlookAI\dotnet`; its .NET 10 stays,
  as on a PC that has 3.1.0.325.
* The profile holds POP accounts with PST files, no Exchange.
* The guest's screen offers 100, 125 and 150 %; the run asks for 200 % as well and says that it is not to be had.
* The pane's Claude Code is the live pane tests' stand-in. Claude Code and Codex themselves are there for their
  settings alone (`-AiApps`, by default `.work\media\ai-apps` with a copy of `claude.exe` and `codex.exe`); without that
  folder the run goes without them and says so. No login goes into a guest.
* `-ClaudeCodeOff` is the other half of the users: those who told 3.1 not to register in Claude Code.

**What was seen**, 3.1.0.325 to one candidate after another, each built and signed as a release is:

| Run | Candidate | What held, what did not |
|---|---|---|
| `20261228-043625` | `5b59dd6a`, v3.2.0.1866 | the update: Outlook ended, setup by itself 7.4 s later |
| `20261228-055138` | `b8a6a853`, v3.2.0.1915 | the update, 43 settings values before it and none lost; the group on the Home tab; one pane request to the end. Not: the uninstall, which took every setting; the pane, cut off at its right edge |
| `20261228-063208` | the same | the same; the pane measured: 10 px over at 100 %, 15 to 16 at 150 % |
| `20261228-064635` | the same, `-ClaudeCodeOff` | the person's "no" for Claude Code survived the update, and its switch in Settings put the entry in and took it out; the uninstall went from 77 values to 0 |
| `20261228-074207` | `41bfd1fb`, v3.2.0.1916, with the uninstall repaired | the uninstall: 77 values before, 75 after, the two gone setup's own `InstallDir` and a time stamp; an uninstall broken off, 70 before and 70 after the next setup; the candidate on a PC that never had OutlookAI. Not, as meant, for their repairs were not in it: the pane, and the two cases without Microsoft's runtime: nobody fetched it at the next Outlook start, and with a download that hung setup still ran after 1,290 s |
| `20261228-101114` | `270c883a`, v3.2.0.1992, with every repair in it | all five cases, every check: the pane inside its edges at 100, 125 and 150 % and dragged; the uninstall as before; setup gave up 120 s after the last byte; the runtime came by itself at the next Outlook start, 91 s later where the download of the start before still hung. A picture showed what no check looked at: the end of an error was cut off in the pane |
| `20261228-112449` | `bd6c4965`, v3.2.0.2024, with that repaired; `Update` alone | the update, 3.6 s after Outlook ended; no setting lost; the whole error on screen at 100, 125 and 150 %. Two checks failed by the script's own fault: it turned the mouse wheel over the instruction box, which keeps the wheel, and so never scrolled the pane |
| `20261228-122443` | the same; `PaneOnly` | every check: in a window made low the pane scrolls to its end at 125 and 150 %, the whole error and the version line under it are in sight there, and nothing lies below |
| `20261228-174024` | `ebb5f8f1`, v3.2.0.2056, with the repairs of setup, update and uninstall | all five cases, every check but one, and that one was the script's own: it called the five values that go on purpose lost (repaired before the last case, where it held). The uninstaller waited for RegisterAI's file; the Outlook opened beside a stalled setup asked for the runtime itself once setup was done; setup said "19 of 40 MB" above its bar, asked again, and ended 122 s after the bytes stopped; at the next start the runtime was there 1 s after Outlook's window. In the case `Update` the released mail server had answered with an error of Outlook's, which the script took for a connection; in `BrokenUninstall` it was connected |
| `20261229-033930` | `a47f8a80`, v3.2.0.2213: all finished branches of 28 December together, and the removal of the copy of Claude Code's configuration; `Update` and `RuntimeRefused` | the update, 3.6 s after Outlook ended, no setting lost; the copy gone after it; without the runtime the copy still there, and gone at the next start, which brought the runtime 1 s after Outlook's window and registered. Five checks failed by the script's own fault: the pane's error for a Claude Code that is not signed in begins with other words than the script looked for. The pictures show the whole error at 100 and 125 % |
| `20261229-064616` | `ee1a9c17`, v3.2.0.2213; `NoCertificate` alone | every check: with the certificate in no store of trusted publishers Outlook asks the same question as with it, "Publisher cannot be verified", loads the add-in once Install is chosen, and does not ask again. So setup's message about a certificate it could not add says that |
| `20261229-112115` | `968a116b`, v3.2.0.2767, and the same commit as v3.3.0.2767; the four practice cases | what the table above says. An Outlook of 7 s that had not answered Windows for five of them was reported as hung to a chat's first question after the update; repaired the same day (`OutlookStartPolicy`). Not shown, by the practice's own faults: a chat, a mail server and a second setup that start while setup copies (setup stood at Inno Setup's page of programs to close, which nobody clicked; that page is gone since), the updater's download on a full disk and a disk that fills up half-way (Windows gave room back in between), the Outlook after a busy one, and Outlook itself for the user with the apostrophe |
| `20261229-111557` | `968a116b`, v3.2.0.2767; `AbortedUpdate`, after which the run was ended | the refused update's message, which nobody answers, ended by itself after 301 s. The rest says nothing: the practice's click on a message did nothing, so it stood there, and the phases after it had an Outlook or a setup in their way. A click that does nothing is noted since |
| `20261229-142422` | `63eb6c8c`, v3.2.0.2874, with an open Outlook no longer taken for what keeps an update out; all five cases | four cases, and `AbortedUpdate` but for one thing: beside a mail server that runs as administrator the uninstaller set aside the 45 files that one ran, and left OutlookAI's folder, empty. Inno Setup's `DelTree` looks into no folder when it may not delete files. Repaired the same day |
| `20261229-173515` | `316df759`, v3.2.0.2943, with that repaired; `AbortedUpdate` alone | that uninstall leaves nothing in its place and says that Windows deletes the 71 files it set aside, and the command it left for that leaves nothing. From Office's loader until OutlookAI had started took 1.3 s again. Not: the message that ends by itself, because the practice clicked it away. A second setup asked under it, and its Cancel lay under the first one's; since then a window that is covered comes to the top before it is clicked |
| `20261229-190918` | the same candidate, with that click repaired | every check but one: the message ended by itself after five minutes, and a second setup said why it waited; 0.7 s from Office's loader until OutlookAI had started. The one was the practice's own: it wanted the administrator's mail server to run on after the uninstall, and that one had ended. It was still starting (59 of its files in use, 71 in the run before), and the ones it had yet to load were gone. The practice no longer asks for that |
| `20261229-142652` | `d65d6abb`, `63eb6c8c` with the practice's repairs, v3.2.0.2885, and the same commit as v3.3.0.2885; `NextUpdate`, `BusyPc` and `OtherPc` | what the first practice run had not shown, but for a disk that stops a write. Ten checks failed, none by OutlookAI's fault: three wanted mail in a chat 1 to 15 s after setup had ended, where Claude Code does not try again or was still starting the server, and seven wanted a full disk where Windows went on writing. The checks say now what may happen there. No Outlook of the version before stood open in this run, because the update had already come through the "full" disk; the run before had shown that |
| `20261230-012857` | `58062c9c` on the main branch of the evening before, v3.2.0.3009, and the same as v3.3.0.3009: setup makes the mail server's first start; `NextUpdate` | every check. A chat opened right after the update read mail at its first question, where the runs before had it wait for its server; setup made that start six times, in 2.3 to 10.5 s, and took 11 to 32 s in all. As before, a chat that is asked or opened while OutlookAI's folder is empty has no mail, and does not get it later |

**What was found.**

* **The update itself loses nothing.** Outlook ended 1.1 s after its window was closed, with an agent's mail server
  connected, and setup started 4 to 7 s after that and took 14 to 36 s. The updater of 3.1.0.325 leaves its 45 MB
  installer in `%TEMP%`; since 2026-12-28 the updater deletes it, and at the next download what earlier ones left.
* **An uninstall after an update from 3.1 deleted every setting.** 3.1.0.325's installer marks the whole key
  `HKCU\Software\OutlookAI` for deletion at uninstall, and Inno Setup adds an update's list to the old one, so a later
  installer that marks only its own value does not take that back. The uninstaller now gives the settings another name
  while Inno Setup works through its list, and the next setup puts back what a broken-off uninstall left there.
* **An update that could not fetch the .NET runtime left the PC without a mail server, and nobody tried again.** The
  update itself came through, and Settings named what was missing; four minutes into the next Outlook start, with the
  runtime to be had again, nothing had fetched it. **And with a download that stopped half-way while its connection
  stayed open, setup waited on**: it still ran 1,290 s after the last byte. Outlook opened normally meanwhile. Since
  2026-12-28 setup asks again after 30 seconds without a byte, gives up after the fourth time, and the add-in fetches a
  missing runtime at the next Outlook start.
* **The new pane was cut off at its right edge**, 3.1's was not. No test had compared the two. Repaired, it still cut off the
  last line of an error ("Then sign in with your Claude subscription in th..."): its height was measured with TextRenderer,
  and a label paints with GDI+, whose lines are higher. Since then the run reads the error from the screen.
* **On a 1024x768 screen Outlook puts the group behind "..."** at the end of its one-line Home ribbon, as it does with
  any group that has no room; the menu ends with a heading "OutlookAI" and "Settings" under it. The run uses 1920x1080.
* **Windows refuses to rename a folder that a program runs from**, when that is a .NET program: measured on 2026-12-29
  with a .NET 11 one, while its single files can be renamed. So a mail server that setup may not stop, because the app that
  started it runs as administrator, keeps every update out; the second one in a row says so.
* **An open Outlook keeps no update and no uninstall out.** Office's runtime copies an add-in's files to
  `%LOCALAPPDATA%\assembly\dl3`, and Outlook runs those: asked who has `OutlookAI.dll` open, Windows names Outlook for that copy
  and nobody for the one in OutlookAI's folder (2026-12-29, 3.1.0.325), and the practice's setups renamed the folder at the
  first try beside an Outlook with OutlookAI in it. The copies are not among the modules of the process, so a check that looks
  for them there finds none. Such an Outlook goes on with the version it had, which setup's page and the uninstaller now say.
* **OutlookAI's folder is not whole for 0.6 to 2.3 seconds of an update**, by the clock in the logs of twelve setups on the two
  guests: from the start of the copying to the registration in Outlook. The setups took 9 to 31 seconds in all, the one whose
  download stalled 145. So a power cut has to fall in those seconds to leave Outlook without OutlookAI. Setup runs again by
  hand then; on 2026-12-29 it had been made to run by itself at the next sign-in, and that was taken out the same day,
  because it brought more ways to go wrong than it closed.
* Outlook that waits at VSTO's question answers UI Automation never, so the guest script reads windows by Windows' own
  list and uses UI Automation for the ribbon alone.

**The mail server's first start (2026-12-29 and 30).** In the practice a chat opened right after an update was still
waiting for its server when it was asked, and had no mail. So the installed server was timed on a build VM (4 processors,
6 GB, Microsoft Defender as Windows sets it up), from its start to its answer to `initialize`. Each number is one start,
in seconds; "busy" is two threads at work for each processor of the VM.

| Start | As it was | The host without .NET's defaults | Setup's own start as well |
|---|---|---|---|
| the first after an update | 12.0, 6.0, 7.7, 9.1 | 5.3, 5.2, 5.0 | 1.8, 1.3, 0.4, 0.4 |
| the one after that | 1.1, 0.7, 0.7 | 0.5, 0.5, 0.5 | 1.6, 1.5, 0.4, 0.3 |
| the first after an update that brings a new .NET | 7.8, 6.7, 7.2 | 10.4, 9.3, 10.0 | 1.5, 0.5 |
| the first after an update, busy | 16.5, 24.5, 32.8 | 13.9, 12.6, 9.9 | 0.9, 1.1, 1.6 |
| the first after a restart of Windows | 5.7, 9.9, 4.8 | 4.6, 6.2, 9.8 | the same server as in the column before |
| the first after a restart of Windows, busy | 19.2, 26.4, 19.2 | 14.4, 8.8, 11.7 | the same server, more or less slow with the load of the host: 25.8, 12.7, 16.7; 48.5, 21.0, 29.6; 5.6, 6.5, 14.2 |

* **The time is Defender's.** It reads each file as the server loads it, one after the other, and takes 4 to 9 s of
  processor time for that where the server takes 0.7. After a restart of Windows it does all of it again.
* **Only a real start takes that away.** Reading every file of the server beforehand, all at once, took 2.0 to 2.3 s, and
  the start after it still 3.4 s: Defender looks a second time when a program loads a file. Setup's start does what the
  server does up to its list of tools. Loading every library as well made it no quicker, and could take 16 s.
* **Setup's start took 3.2 to 14.6 s**, on a host that was 40 to 100 % busy, and setup as a whole 10 to 31 s, the first one
  on the machine 47. In the runs without it, on a quieter host, setup took 9 to 10 s.
* **The COM host is not in it**, which a chat starts at its first call about mail. That call answered 0.7 to 1.4 s after
  it was made instead of 0.6 to 0.8 s.
* **Without the defaults** the server's own processor time for a first start after a restart, busy, went from 1.7 to 0.7 s
  (the middle of three), and Defender's from 10.6 to 6.3 s.
* **Precompiling (`PublishReadyToRun`) stays out.** The MCP SDK, Microsoft's Extensions libraries and the server's own
  assembly were compiled ahead for x64, twice, side by side with the same version without it. The server's own processor
  time for a first start after a restart, busy, was 0.66 s without and 0.72 s with it, and 0.73 and 0.75 s the day before.
  A third set said 2.06 and 0.86 s, but the host was busier for the first of the two, and a VM's processor time grows with
  that. Right after an update, busy, a chat waited longer with it: 4.6, 2.6 and 5.5 s. It also takes Microsoft's signature
  out of 20 files, and 1.4 MB of the updater's 50. Compiled whole, the installer was 3,624 bytes over those 50 MB.
* **Not measured:** many chats that start a server at the same moment, as after a restart of Windows; Defender with new
  signatures or its cloud asked; another virus scanner; a PC that is not a VM.

### 4.20 What a draft looks like when it leaves Outlook - the Outlook guests, 2026-12-28

**Why this section exists.** The research for question 223 found that the signature's picture arrived as an attachment
not marked hidden in 6 of 6 mails, and hidden in others. The received copy in Outlook does not say how a mail
travelled, so `T2/LiveDraftOnTheWireTests` reads each mail raw from the guest's own mail server (`T2/SinkWatch.cs`,
through smtp4dev's REST API) and takes it apart (`T2/WireMail.cs`). It sends only to the hub itself, and runs only when
it is selected alone:

```
pwsh -File Testbed/host/Invoke-LiveTierOnGuest.ps1 -Kind Indexed -FilterSuffix '&FullyQualifiedName~LiveDraftOnTheWireTests'
```

The regular check in the live tier is `T2/LiveDraftsLeaveAsNormalMailTests`: one mail of each kind, and a new mail and a
reply to a plain-text mail after `update_draft`.

**What it found: the picture was never the fault, the hidden ones were.** An inline picture out of an ordinary mail is
marked by its flags (5) and not by the hidden mark; that is how Outlook reads one. The pictures that arrived hidden came
out of a `winmail.dat`. Outlook's "Message" page (`Inspector.ModifiedFormPages.Add("Message")`), which OutlookAI added to
a draft from 2026-11-18 so that an edit was kept without a window (Q208 B, in no release), stays in the saved draft as a
form of its own, and Outlook then sends the mail as plain text with a `winmail.dat`: no HTML, no picture, for everyone
without Outlook.

**The first run**, `20261228-072243-indexed-98f8b8545f01` (`OutlookAI-Indexed`, Office LTSC 2024, no add-in, PASS), on a
commit of master with the page still in the product:

| How the edit reached the draft | Left as normal mail |
|---|---|
| the Message page, by the product and by the test, in all four kinds | 0 of 72 |
| the window activated once and hidden again, the item saved (as in 3.1.0.325) | 11 of 11 |
| typed and sent by hand, no OutlookAI | 8 of 8 |
| no page; the editor read directly, a property of the open mail set and set back, `Close(olSave)` | 2 of 2 |

A twelfth draft whose window was activated got no editor and was not sent. Nothing undid the page: not removing it again
before the close, not adding and removing it before the edit, and on the saved draft not `PidLidUseTnef` set to false,
the send format, the recipient's rich-text setting, the form's traces deleted, the body assigned anew, nor all of these
together. The page leaves `PidLidFormStorage` (0x850F), `PidLidPageDirStream`
(0x8513), 0x8515 and `PidLidCustomFlag` (0x8542, 0x01000000). Only the last can be read through
`PropertyAccessor`: it was set on 72 of 72 drafts with the page and on none of 25 without. In the 72 `winmail.dat` files
every named property was Outlook's own; none was OutlookAI's.

**The repair, and the second run.** The page is out of the product. The editor is read directly, and before
`Close(olSave)` the open mail's importance is set to another value and back (`DraftEdit.MarkChanged`), which is what
makes Outlook keep the edit; the saved draft is then opened again and compared (`DraftEdit.WasKept`). The first draft of
an Outlook without a window activated its window once, as in the table; since then it shows none (section 4.22).
`20261228-083605-indexed-50bc5e0d3bf8`
(`OutlookAI-Indexed3`, Office LTSC 2024, no add-in) made 107 drafts, sent 105 and read each raw; the other two are the
controls that were not kept:

| Outlook | Drafts of the product | Left as normal mail |
|---|---|---|
| with a window | sent by the product, 10 of each kind | 40 of 40 |
| with a window | typed in by hand after OutlookAI, sent by the window's button, 3 of each kind | 12 of 12 |
| with a window | revised by `update_draft`, 3 of each kind | 12 of 12 |
| with a window | signature taken out and put back by `update_draft`, a new mail and a reply | 6 of 6 |
| with a window | with a file attached, a new mail and a forward | 6 of 6 |
| none, five fresh starts | the first draft of each, its window activated and shown once | 5 of 5 |
| none, five fresh starts | the 20 after them; no window shown, no foreground taken | 20 of 20 |

The controls went wrong as they must: a mail given the page left with a `winmail.dat` (2 of 2), and an edit closed
without the change to the open mail was not kept, and the product's look at the draft said so (2 of 2). No mail named
OutlookAI anywhere but in what the test wrote. A rich-text draft a person had made, sent as it was and after
`update_draft`, left as ordinary HTML and text too.

The run ended with exit 1, for three of the twelve revised drafts: `update_draft` on a reply to a plain-text mail wrote
over its signature. The mail itself was ordinary plain text. Outlook marks no signature in plain text, and that repair did
not touch the code that takes it for text; the next one did (section 4.22), and both tests hold such a reply to its
signature too.

**Office LTSC 2021 gave the same numbers.** `20261228-095116-unindexed-305ccdd1b653` (`OutlookAI-Unindexed3` from
`CP-18B-OFFICE2021`, no add-in, PASS): every count of the table above again, 101 of 101 drafts of the product as normal
mail, five windows for five fresh starts and none for the 20 drafts after them, and the four controls wrong as they must
be. For the run that checkpoint stood in the checkout's `testbed.json` as the guest's frozen one, and was taken out after.

**The quoted mail of a plain-text reply.** The mails of the second run showed it gone: 23 of 23 replies to a plain-text
mail held the text and the signature, and nothing of the mail they answered. Outlook marks no quoted mail in a plain-text
draft, so all of it counted as the text that is replaced. Since then a reply or forward Outlook has just made has all it
holds marked as the quote before anything is written (`UnmarkedQuote.MarkWhatIsThere`), and a saved one from the line
Outlook puts above it (`MarkFromItsHeader`). `LiveDraftOnTheWireTests.AReplyOrForwardOfAPlainTextOrRichTextMail_KeepsTheMailItQuotes`
read 46 drafts of the product raw in `20261228-105600-indexed-9904fcab100c` (`OutlookAI-Indexed`, Office LTSC 2024, no
add-in), replies, replies to all and forwards, 41 from an Outlook with a window and 5 in two fresh starts without one:

| Mail answered or forwarded | Text, signature and quoted mail, each in its place | `update_draft` keeps the quoted mail | and the signature |
|---|---|---|---|
| plain text | 23 of 23 | 8 of 8 | 0 of 6 (repaired since, section 4.22) |
| rich text | 22 of 22 | 8 of 8 | 6 of 6 |
| HTML, as a control | 1 of 1 | | |

In a rich-text reply Outlook marks the quoted mail itself, and both its marks are still there when the saved draft is
opened again. Above the quoted mail of a rich-text one stands one paragraph: 45 underscores, then the lines From, Sent,
To and Subject with line breaks between them.

That run ended with exit 1, because 19 of the 22 rich-text drafts left with a `winmail.dat`, without the page and without
its flag (0x8542): every reply, and the forwards that held the signature's picture. Whose doing that is, the next run asked.

**A rich-text mail is answered in rich text, and Outlook decides how that leaves.** `20261228-113826-indexed-b4fdd9d11a84`
(`OutlookAI-Indexed`, Office LTSC 2024, no add-in, PASS) made the same replies and forwards in three ways and read the 48
raw: by hand, so opened, typed in and sent in Outlook's window by the test, with no code of OutlookAI's; by the steps of
3.1.0.325, whose window was shown and whose draft was saved by its close (the code for that is commit 960c4f3a, taken out
again after the run); and by the product. Half of them answer a
rich-text mail in Sent Items, half one that was received as rich text:

| Left with a `winmail.dat` | by hand | by the steps of 3.1.0.325 | by the product |
|---|---|---|---|
| a reply, with a picture or without | 8 of 8 | 8 of 8 | 8 of 8 |
| a forward with a picture: the signature's, one put in, or one in the forwarded mail | 6 of 6 | 6 of 6 | 6 of 6 |
| a forward with no picture in it | 0 of 2 | 0 of 2 | 0 of 2 |

The reply's recipient is in the draft as an address that can read rich text, which the forward's typed address is not (the
one-off entry id has 0x8000 for the first and 0x8001 for the second, `MAPI_ONE_OFF_NO_RICH_INFO`); Outlook takes that from
the mail it answers. A picture in a rich-text mail is an object of its own (attachment method 6) and not a file, which is
the likely reason for the forwards; that was not looked into further. The test that holds the product to leaving as a
person's own does is `AReplyOrForwardOfARichTextMail_LeavesInTheFormAPersonsOwnDoes`.

**A mail its sender signed in Outlook.** Outlook sends its hidden mark of the signature along with an HTML mail, and in
an answer the mark of the quoted mail too. `AReplyOrForwardOfAMailSignedInOutlook_KeepsItsSendersTextAndSignature` asked
whether a reply takes them over, in `20261228-104706-indexed-383751952956` (`OutlookAI-Indexed`, Office LTSC 2024, no
add-in, PASS). Both mails arrived with their marks, and Outlook dropped them: 10 of 10 fresh replies and forwards, four
of them made without a window, four in Outlook's own and two there with a default signature set, had one mark,
`_MailOriginal` at the new From line. All 35 drafts left with the text, their own signature, and all that the senders
wrote and signed, each once and in order; so did the AI pane's three steps in each of six windows (18 of 18). The rule
that a signature's mark below the start of the quoted mail is never the draft's (`ComposeDocument.HasItsOwnSignature`)
therefore guards against a case Outlook did not make; what it does repair is a signature a person moved down there. A
default signature for replies, set while Outlook ran, did not go into a reply that Outlook then made in its window.

**The whole class on the release's tree, on both Office versions.** `20261228-124445-indexed-743035226a09`
(`OutlookAI-Indexed`, Office LTSC 2024) and `20261228-124456-unindexed-743035226a09` (`OutlookAI-Unindexed3` from
`CP-18B-OFFICE2021`), both PASS without the add-in, 220 of 220 mails right on each. Office LTSC 2021 gave the same numbers
in every row: Outlook dropped the senders' marks there too, 10 of 10, and the same rich-text mails left with a
`winmail.dat`, made by hand or by the product.

**The page on a mail that is thrown away: Word loads, and nothing is seen.** The page may never be on a draft that is
kept, but it does load Word in an Outlook without a window. Question 223 asked whether it can do that on a mail that is
never saved, so that the first draft after a start needs no window either. `20261228-145731-indexed-b363a408ed6b`
(`OutlookAI-Indexed3`, Office LTSC 2024, no add-in, PASS; the measuring code is commit 11814bb0, taken out again after
it) did so in eight fresh starts without a window, a program of the test's in front as the person's own, four of them
with the foreground lock run out:

| | The page on a thrown-away mail | The window activated once, as OutlookAI did then |
|---|---|---|
| the editor was there | 8 of 8, after 421 to 8,054 ms; a plain read before it gave none (4 of 4) | 4 of 4 |
| a window was shown | 0 of 8 | 4 of 4 |
| the person's program was not in front | 0 ms, 8 of 8 | 1,474 and 1,328 ms with the lock run out, 0 ms in the two others |
| the drafts after it: editor by the plain read, no window, left as normal mail | 42 of 42 | 4 of 4 |

Nothing stayed behind: no top folder of any store had an item more or fewer (8 of 8). The editor still came by a plain
read 180 s later (2 of 2). The lifetime pin has to be there first: without it the close of the thrown-away mail ended
Outlook (`20261228-131105-indexed-929534fa3c15`, 1 of 1). That run was red for it, and because the test asked every
store for its Drafts with `GetDefaultFolder`, which makes the folder where there is none; the tripwire saw it, and the
checkpoint took it back. An earlier measurement for question 223 saw the page on a draft that is kept take the
foreground for 188 to 634 ms on the first load with the lock run out; why it did not here is not known.

**What a draft costs a person who types in Outlook's own window.** In the same run a key was typed into that window
every 40 ms while twelve drafts were made. With the plain read, which the product does now, the keyboard never left his
window and no key went into a draft (6 of 6). With the page the hidden compose window took the keyboard for 777 to
1,221 ms, and what he typed became a recipient of the draft (6 of 6).

**Not measured:** an Exchange account; the thrown-away mail on Office LTSC 2021, where the page was measured on the saved
draft that the product puts it on, and the typing with it (section 4.22, "The runs"); and what an edit that changes no text
(a picture alone) looks like to the product's own look at the draft, which cannot see one.

### 4.21 A mailbox that is not one of the user's own accounts - `OutlookAI-Exchange` (Q109, Q160, Q203 (d))

**Why this section exists.** What Outlook does in a shared or delegate mailbox - which signature it puts in a reply
there, and as whom - decides what OutlookAI has to do, and nobody had seen it on a test machine: the shared test mailbox
asked for on 2026-10-03 never came. It is not needed. The Exchange VM's real mailbox has Full Access to its test
account's mailbox, so in a second Outlook profile that holds only the real mailbox's account, the test account's mailbox
opens as somebody else's. Nothing is written in the real mailbox, and no test writes in a mailbox that is somebody
else's; so the mails to answer are put there first, by a run in the profile that holds the test account.

**The runs**, one call each, on a commit that has `T2/LiveSharedMailboxTests`:

```
pwsh -File Testbed/host/Invoke-LiveTierOnGuest.ps1 -VMName OutlookAI-Exchange <commit> -SharedMailboxSeeds
pwsh -File Testbed/host/Invoke-LiveTierOnGuest.ps1 -VMName OutlookAI-Exchange <commit> -SharedMailboxName '<the test mailbox's display name>'
pwsh -File Testbed/host/Invoke-LiveTierOnGuest.ps1 -VMName OutlookAI-Exchange <commit> -Checkpoint <the newest checkpoint>
```

1. **The mails.** One test, in the VM's own profile: eight tagged mails sent by the test account to itself, two left in
   its Inbox, one HTML and one plain text, and six moved to a test folder inside a test folder, the shape Outlook nests
   and the index lists flat. They stay: `T2/LiveKeptItems` tells the end-of-run sweep so, in a run the host recorded in
   the test account and nowhere else, and the ledger hands the run's marker to the sweep of the next run there. So no
   other run may use the VM between this one and the next.
2. **The second profile.** Its display name is the one thing the command line has to give, because no tracked file may
   hold it: the first run writes it in its `live.trx`, on the line `THE NEXT RUN` (`console.txt` has it too, in
   UTF-16, where a plain search misses it). The runner
   closes Outlook and restarts Windows, makes the empty profile `OutlookAI-Shared` and the default one
   (`guest/Set-DefaultOutlookProfile.ps1 -CreateEmpty`), sets both data files aside and has the search index rebuilt - a
   second data file of a mailbox gives its name two roots in the index, and the tests' scope finder never picks between
   two - and answers Outlook's own account setup for the real mailbox (`host/Invoke-ExchangeSignIn.ps1 -Mode NewProfile`,
   which types no password when Windows still holds the sign-in). Then Outlook closes again, the data file it made
   meanwhile goes aside too, because it can lack folders of the other mailbox (below), and with it closed come that account's two
   default signatures, both test signatures (`guest/Set-SignatureSettings.ps1 -Scenario NoSetting`), which it reads when
   it starts. That script runs on this VM only in that profile, and only while the policies that keep Office from copying
   signatures to the mailbox are set (section 4.4a, R3). With Outlook still closed the runner also turns on OutlookAI's
   setting "Keep shared mailboxes fully cached" (`DisableSyncSliderForSharedMailbox` 1 under
   `HKCU\Software\Microsoft\Office\16.0\Outlook\Cached Mode`). Outlook keeps a shared mailbox as many months as the
   account that opened it, and a search refuses for one that is not kept whole. That refusal advises this very setting and
   a restart of Outlook, so the run tries the advice too. The summary's line `shared` says when it was set and when Outlook
   started after it, and a run in which it did not stand before that start ends as not tested. On this VM a search does not
   refuse without it either: OutlookAI's "All" for accounts that are added later (`SyncWindowSetting` 0) stands in the
   user's settings, and the account of the second profile got it (read 2026-12-30). The settings are `machineProfile`
   `ExchangeGuest`: every write is refused in both mailboxes, and both are counted before and after.
   The run takes every `Requires=DelegateStore` test, one of which drives the MCP server, and the measurement: a new
   mail, a reply and a forward there, HTML and plain text, each window closed unsaved within seconds - Outlook saves an
   open one by itself after three minutes. Its control is a new mail of the real mailbox's account, which must hold that account's own default.
   The VM rests on the second profile, so that the same run can be repeated after a change.
3. **The way back.** The checkpoint restores the first profile, the signature folder and Outlook's settings, the one
   for shared mailboxes too, and that run sweeps the eight mails by the first run's marker. The runner refuses an
   ordinary run on the second profile that does not name a checkpoint.

**What Outlook does there (2026-12-29, Outlook 16.0.17932).** `20261229-084340-exchange-a8882278d7eb` put the mails in
and `20261229-090740-exchange-a8882278d7eb` measured, 7 of 7 tests passed, nothing more or less in either mailbox after
it. The account had one test signature as its default for new mail and another for replies and forwards:

| The window | The signature Outlook put in | Sent from | On behalf of |
|---|---|---|---|
| a new mail of the user's own account (the control) | the account's own, for new mail | the account | nobody |
| a new mail made in the other mailbox | the account's own, for new mail | Outlook names none | nobody |
| a reply and a forward of an HTML mail there | the account's own, for replies | the account | the other mailbox |
| a reply and a forward of a plain-text mail there | the account's own, for replies | the account | the other mailbox |

So Outlook looks at the account and not at the mailbox: whoever answers from a shared mailbox gets his own signature.
Outlook names the account in `MailItem.SendUsingAccount` as soon as `Reply()` or `Forward()` returns, before any window is
open, and `OutlookComSession.SignatureAccountOf` goes by that where no account delivers to the mailbox (Q203 (d)). Until
then `reply_draft` and `forward_draft` put none in there. The test holds the two together: for each reply and forward it
writes what `SignatureSelector` decides (`DECIDED`) beside what Outlook put in (`MEASURED`), and fails when they differ;
`20261229-100445-exchange-2eb5cc0cbb8f`, the same run with that change, had them equal, 5 of 5, and passed 7 of 7.

Choosing another signature by hand there was not measured. Outlook said in every window that its Signature button was
enabled and visible, but the compose window's one-line ribbon kept it behind "More Commands", and UI Automation did not
reach it there, with those buttons opened either. Nothing OutlookAI does hangs on it: a signature somebody names goes in
(Q203 (a)).

**A folder of that mailbox can be on the server and not in Outlook at all (2026-12-29 and 30).** The mailbox's server had
39 folders, 17 of them inside another, and Outlook listed 31, 10 of them inside another. Four of those missing are for
mail, and one held the six mails of the first run; its parent stands in the folder pane with nothing below it. The six
mails had reached the search index in the first minute, and stayed there. This lasted from the profile's first minute, at
18:05 UTC on 2026-12-29, until 00:30 the next night, when the profile was taken away, and none of this changed it, each
watched for two to four minutes (`20261229-204942-exchange-14865ed2ad57`, `20261230-004027-exchange-370552fd9e69`):

- Send/Receive; `goto_folder` on the folder above it; opening the missing folder by the id its server gives, which worked
  and showed six items; showing it in a window by that id; a new start of Outlook, and `goto_folder` again after that;
- "Keep shared mailboxes fully cached" at 0 with two new starts, taken out, at 1, and taken out again, a new start each.

**A new data file brought them back, and the setting is not the cause (2026-12-30).** The profile was made once more, with
the setting, and lacked the same folders and mails. Then Outlook made its copy anew seven times, its .ost set aside each
time, by turns without the setting (five) and with it (two), and opened each copy once more without it (three) or with it
(four). All 14 times every folder for mail was there 6 to 14 seconds after Outlook's start and stayed for the two to three
minutes it was watched, 38 folders of the 39 (`20261230-022756-exchange-51b3360ea924`, on commit 51b3360e, never merged).
That run ends red: the new data file gives the holidays in the calendars other ids, 133 before and after in one mailbox
and 57 in the other, and the count of the mailboxes takes that for a loss.

What is not known is why the copy a new profile starts with lacked them, twice with the setting on and not on the morning
of 2026-12-29 without it. Outlook runs only half a minute there after the account was added, so its first download may
have been cut off. The runner now sets that first data file aside as well.

OutlookAI tells the truth meanwhile. A search is held back once with the number of mails on the server alone and the
folder most of them are in, and the same call with the code of that answer then answers and says it first; `find_folder` finds no such folder. A test
of the shared mailbox waits two minutes for it, once in a run (`T2/LiveSharedMailboxArrival`), and then holds a search to
one of the two answers: all of it, or held back with the server's own number.
`T2/LiveStaleIndexRowTests.DelegateHitsInANestedFolder_AreReadable_ViaTheFlatLeafName` proves nothing where the nested
folder is away, and says so.

**What counting that mailbox costs, and why (2026-12-31).** On a PC with two shared mailboxes a check of all mailboxes took
16 to 20 s, nearly all of it for those two, because `CountMailboxes` got no table of them (0x80070005) and Outlook was
asked folder by folder. Measured here, on the second profile, in read-only runs up to
`20261231-185226-exchange-ae565c56d35f`, which passed with all 13 tests:

- The copy refuses only who asks for reading alone. With `MAPI_BEST_ACCESS` it opens in 5 to 25 ms.
- It does not hold every folder: 22 or 23 of the 40, among them all that had an item in them. `OpenEntry` with
  `MAPI_CACHE_ONLY` says so at once (0x8004010F for one it does not hold), and `MAPI_NO_CACHE` opens the server's folder
  through the same store.
- For each folder it does not hold, Outlook and the copy's own tables ask the server three times, 35 to 45 ms each on a quiet
  line, and they do it again at every question. That is the time: no processor is at work in it.
- The way taken: the server's list in one table (5 questions with the Inbox, 0.3 s), the numbers from the copy (0 ms a folder),
  and the copy's own tables of the top and of each folder for mail it holds, to see that it has the same folders (about 23
  questions). Each of Outlook's 37 folders had the same number in every comparison.
- **On a quiet line** the finished version was measured, once, in the run named above: 0.9 to 1.8 s, where Outlook took 2.5 to
  4.0 s folder by folder in the same minutes, and 1.2 s against 2.5 to 2.6 with every processor at work. A check of both
  mailboxes took 1.0 to 1.9 s there and a search over both 1.4 to 1.6 s.
- **On a busy line** only the two versions before the last repair were measured, which ended in the comparison, after about 25 of
  the 30 questions, and then had Outlook counted folder by folder. Beside each other: 4.6, 5.5 and 2.7 s against 7.5, 9.6 and
  8.0 (`20261231-182220-exchange-75158d43ad73`), and 2.7, 1.9 and 2.8 s against 5.5, 5.6 and 5.8
  (`20261231-183946-exchange-b743cde0fb3a`). The finished version asks some five questions more.
- **Before all this**, on a line that was busier still (Outlook's own count took 5.7 to 15 s), a check of both mailboxes took 8.0
  to 9.9 s after the first one and a search over both 8.5 to 12 s. That is not to be held against the quiet line's figures.
- A folder of the copy has to be opened by the id its parent's table gives. Opened by the id that lasts, which is Outlook's, it
  has the right number of items and a table without a row in it, also where folders stand in it.
- Not taken: the copy's own tables for everything (2 to 5.6 s); asking Outlook how many folders stand in each
  (`Folders.Count`, 2.6 to 6.5 s, because it makes the same tables anew each time); each folder by its id (57 to 72 ms a
  folder); the server's numbers alone, which miss a mail filed on this PC a moment ago. The copy does not keep the number of
  folders in a folder up to date (`PR_FOLDER_CHILD_COUNT`), so that says nothing.

Not measured: how soon a folder made in a shared mailbox on this PC is on the server, because no test writes in this profile,
which is why the copy's folders are compared with the server's at every count; and whether two shared mailboxes are read side by
side, because there is one here. Two sessions on this one waited for each other.

**The top folder of a mailbox Outlook does not cache** (section 4.9's open question) is read between 2 and 3, by hand
under a lease (`host/Set-TestbedLease.ps1`), on the second profile: Outlook closed by `host/Restart-Guest.ps1 -Execute`,
the value `CacheOthersMail` 0 under `HKCU\Software\Microsoft\Office\16.0\Outlook\Cached Mode`, which is what Outlook's own
"Download shared folders" writes when it is off, and then section 4.9's probe:
`guest/Measure-FolderIdResolution.ps1 -Section Roots -Repeat 2 -StartWithNoWindow -HostCut <folder>`. The value goes back
afterwards. Section 4.9 has what it read on 2026-12-29.

### 4.22 Drafts that are what was asked - the Outlook guests, from 2026-12-28 (question 223 (a))

**Why this section exists.** The measurements for question 223 found faults in the drafts OutlookAI makes that lose a
person's text or show him what he did not ask for: a reply to a plain-text mail held the new text and the signature, and
the quoted mail was gone, 4 of 4; the first draft in an Outlook with no window put its window on the screen; a draft that
was open lost its window to an update, and Outlook ended with it, 5 of 5 (section 4.17). And a draft that Outlook had not
kept as asked was reported as made. `McpServer/README.md` says how each repair works; this section says how it is proven.

**Word is loaded unseen, on a draft and not on a new mail.** Section 4.20 has the page on a new mail that is thrown away:
it loads Word, and nothing is seen. The product puts the page on the stored draft instead, opened by its EntryID for that
alone, closed with `olDiscard`, and opened again to be written (`ComposeSurface.LoadWordUnseen`). So Outlook gets no mail
besides the draft that was asked for. The other reason was section 4.6: closing an inspector on an object that Outlook had
just made crashed Outlook about once in 40, and eight closes would not show a fault that rare.
`20261228-180911-unindexed-4e2d960a7205` (`OutlookAI-Unindexed`, Office LTSC 2024, no add-in, PASS, no crash; the measuring
code is commit 4e2d960a, never merged) did both many times over, in seven fresh starts without a window:

| | The page on a saved draft, opened by its EntryID | The page on a new mail |
|---|---|---|
| fresh starts | 5, three with the foreground lock run out | 2 |
| the first load | 5 of 5, after 576 to 906 ms; a plain read before it gave no editor (5 of 5), one after it did (5 of 5) | 2 of 2 |
| a window was shown; the person's program was not in front | 0 of 5; 0 ms, 5 of 5, looked at every 10 ms | not looked at |
| 500 times in one Outlook | twice: the editor 1,000 of 1,000, no crash | twice: the editor 1,000 of 1,000, no crash |
| the draft afterwards | no custom form, and what `update_draft` wrote in it left as normal mail, 5 of 5 | - |
| the 20 drafts made after it | editor by the plain read, no window, left as normal mail, 20 of 20 | - |

The crash of section 4.6 did not come on the new mails either; what those had there and these do not was not looked into.
Windows did announce Outlook as the foreground three times at each first load, with none of its windows visible, and each
look in between found the person's program in front.

**A draft that is open is changed in its window.** On a saved draft Outlook gives the window a mail object of its own, so a
second object, opened by the EntryID and saved, leaves the window with the old text, which its next save puts back. Read, that
second object gives the window's text, also what is not saved there yet (LTSC 2024, `20261229-085148-indexed-44e9dd5757ab`),
so comparing the two says nothing: `send` goes by what the window's own mail says (`Saved`), which is False there after typed
keys and after a program's edit of the text.
`update_draft` therefore looks for a window that shows the draft and works on the mail in it (`OpenDraftWindow`). The same
run changed a draft in its open window, in an Outlook with a main window and in one without: a text written there and saved
through the window's own mail was in the stored draft and the window stayed (4 of 4), and one `Undo` took back a text that
was not saved yet (4 of 4).

**An update that is refused takes back its own change and no other** (2026-12-31, Office LTSC 2024, on `OutlookAI-Unindexed`).
The whole unindexed tier had shown a window that held the text of before an earlier, saved update after the next one was
refused, because somebody was typing. The failed change was undone until the text read as it did before the call, which it
never does again once a key came in between, so the undoing went on into older steps. With a key every 15 ms in the text while
a second update runs, it came on demand: 8 of 8 rounds were refused, and in 5 the window held a text of before the change,
once that of before the earlier update too, while the message said that it showed a part of the change
(`20261231-082647-unindexed-1814a2d30cd0`, the code of before the repair). What Word does with the keys, measured in
`20261231-085021-unindexed-0b85b2d2faef` with code that is not kept:

* Keys typed while a custom undo record is open are in the record, and those that came right after its end went with it too.
  One `Undo` took all of that back at once in all four cases: two with keys and two without, one of them with the mail saved
  inside the record and one with it saved after.
* A hidden bookmark set inside the record is gone with that `Undo`, 4 of 4. That is how the step knows its own end now
  (`OneUndoStep`).
* `Redo` answers False once a key was typed since the `Undo`, 2 of 2, and True when nobody typed, 2 of 2. So one step too many
  cannot be made good while somebody types.
* With 15 ms between two keys and five calls for each step, each `Undo` took the one key that had come since the last, a
  hundred times over (`20261231-091236-unindexed-371e6059b4bb`). With two calls for each step it keeps ahead.
* A mark with nothing in it, at the place where a new text is written, is gone with the old text and comes back with the
  `Undo` (`20261231-105726-indexed-b473dfded870`). So where Word gives no undo record, and the mark is the first step of
  the change, it does not have to be there at the end.

What a person types while the refused update runs is lost with it: about 45 of 130 keys at 15 ms, which is some 0.7 s of
typing on this guest. The rest, typed before and after, stays. The message says so.

With the repair all 51 updates that were refused were taken back, with the signature as it was, 32 of them with a key every
15 ms and 19 with one every 40 ms: `20261231-092520-unindexed-c4d0c48b40e3`, `20261231-095642-indexed-931fd29b2258`,
`20261231-114558-unindexed-14d42671217b` and `20261231-122652-indexed-14d42671217b`, two of them the whole class
`LiveDraftAsAskedTests`. The tests of the pane and of the draft edits passed with the add-in in
`20261231-105726-indexed-b473dfded870`. All of this on Office LTSC 2024; LTSC 2021 was not measured.

**T1.** `UnmarkedQuoteTests`, `UnmarkedSignatureTests`, `UnmarkedDraftTests`, `RefusedDraftWriteTests`, `DraftAsOpenedTests`
and `DraftReadBackTests` hold the repairs and the comparison to made-up drafts; `DraftEditTests` holds the loading of Word to
stand-ins for Outlook's objects, and the page to the one place that has it; `OpenDraftWindowTests` where an open draft is
found; `ComposeOnReopenedDraftTests` holds the order
of the steps in the source. Two things T1 alone holds: a draft whose editor does not show where its quoted mail or
signature begins, though the stored draft has it, is refused before anything is written (`PartNotInEditor`), which no
Outlook did in a measurement; and `update_draft`'s answer for a draft that reads back differently.

**Live**, for the PST guests alone where it writes signatures (`Requires=LocalSignatures`):

* `T2/LiveDraftAsAskedTests`, in the lifecycle collection because it ends Outlook:
  * The first draft of each kind - new, reply, reply to all, forward - is the first in a fresh Outlook with no window, with
    a second one and an update after it, twice with the foreground lock run out. A program outside logs every window of
    Outlook's that shows, and none may.
  * An Outlook that is told that it refused an editor makes one draft through its window, and the next without.
  * A draft that is open is updated with its window staying, in an Outlook with a window of its own and in one without:
    the same window holds the new text, Outlook runs on, a minimized window comes up only when the draft is to be shown,
    and after the window is closed without saving the stored draft has the change.
  * A draft made with a file of 21 MB, which Outlook does not take for an internet account, has to come back as the error,
    and the remedies the error names have to work. An address asked for twice may not be called wrong.
  * A name typed key by key into the To line of the draft's own open window, and a subject and a text put there and not
    saved, stay where an update writes something else. An update that is refused - the draft is a reply of another mail
    program, whose quoted mail Word does not show - leaves that window open with what was typed there, and the next one
    that is not refused saves it. (Protecting the document, to have Word refuse every change, is not possible: in a mail
    Word answers "This command is not available", on Office LTSC 2021 and 2024.)
  * A reply begun in the reading pane with the ribbon's own Reply, with a line typed in it and saved as Outlook saves it by
    itself: an update of its text is made in the pane, one `Undo` there takes it back, and an update that is to be shown
    leaves it in the pane too. Closed without saving, the stored draft has both changes. No test guest opens a reply there, so
    the test says NOT RUN on them (below).
  * Letters typed key by key in the text of the draft's own window: `discard_draft` refuses while they are not saved, `send`
    without a code shows them and says that the window held changes, a second one gives the same code, and then the
    draft may go and its window goes with it.
  * Six updates of a draft while somebody types a letter every 40 ms in its text: each is made, or refused with the text of
    before in the window, and the signature stays below it, whole and once.
  * Eight pairs of updates, the second of each while a letter comes every 15 ms: after a refusal the window has the text and
    the signature of right before the call, or the refused text when the error says so, and never an older one. And a step
    that fails without having written anything, after a change of the format alone and after a new text, with Word's undo
    record and without: the draft is as it was each time, with no mark left behind.
  * A mail written in Outlook has Outlook's marks in it, over its sender's signature and over what he quoted: replies to
    one and forwards of one, with a signature and without, updated and given another, keep all of it.
  * A reply begun in another mail program keeps the mail it quotes, for the way Outlook's apps write one, Gmail's and Apple
    Mail's: a new text is refused as the draft came, open in its window, typed in, saved, and closed again.
  * 18 calls with a person typing in Outlook's own window, a key every 40 ms: every draft goes to whom it was asked for,
    with none of the keys in its text.
* `T2/LivePlainTextDraftTests`, with Outlook's window open: replies and forwards of a plain-text and of a rich-text
  mail, their text, signature and quoted mail in that order, through an update of the text, one by HTML with a link, a
  table and lists, a change of the signature and its removal; and one made with a file, which an update has to leave.
  Outlook writes a link's address, a list's marks and a file's place into such a text, and none of them may be called a
  fault: the test prints what the draft holds.
* `T2/LiveSendTests.WhatStandsUnsavedInTheDraftsWindow_IsShown_AndIsWhatGoesOut`: a correction in the window's text is in
  the preview, a second one makes the first code `draft_changed`, and the mail that arrives has both.
* `T2/LivePaneTests`, in `LivePaneTests.Unmarked.cs`: beside a reply begun in another mail program the pane refuses before it
  calls Claude, and beside a saved plain-text reply another signature takes the place of the one that is there.

**The runs**, 2026-12-29. What has run on Office LTSC 2024 (`OutlookAI-Indexed` and its clone) and on LTSC 2021
(`OutlookAI-Unindexed3`, at its checkpoint `CP-18B-OFFICE2021`), counted over the runs in which the test passed:

| | Office LTSC 2024 | Office LTSC 2021 |
| --- | --- | --- |
| The first draft in an Outlook with no window, four fresh starts a run: windows shown; the person's program not in front | 3 runs: 0; 0 ms | 2 runs: 0; 0 ms |
| 18 drafts and updates while somebody types in Outlook's window | 2 runs, 1,233 keys, none in a draft | 2 runs, 1,108 keys, none in a draft |
| An update of a draft that is open, in its window, which stays | 3 runs | 2 runs |
| What a person typed in the draft's window stays there; replies to a mail written in Outlook keep all of it | 2 and 3 runs | 1 and 2 runs |
| Plain-text and rich-text mail keeps its quoted mail (`LivePlainTextDraftTests`) | 2 runs | 2 runs |
| Every kind of draft leaves as normal mail, without a winmail.dat (`LiveDraftsLeaveAsNormalMailTests`) | 2 runs | 2 runs |

The runs are `20261229-034221-indexed-73b67ff54c3c`, `20261229-055642-indexed-d20a57c91554`,
`20261229-085148-indexed-44e9dd5757ab` and `20261229-121901-indexed-7c49bea94884` on LTSC 2024, and
`20261229-034231-unindexed-73b67ff54c3c`, `20261229-055644-unindexed-d20a57c91554`,
`20261229-092633-unindexed-40c41410adfb` and `20261229-121901-unindexed-7c49bea94884` on LTSC 2021. What was red in one of
them was a fault of the product or of a test, and is repaired. Since then a refused update leaves the draft's window with what
was typed there on both versions, and a file Outlook does not take comes back as the error on LTSC 2021. The crash of the first
run is in section 4.15. Not measured: an Exchange account, and an Office in another display language than the guests have.

Every live test of drafts and of the pane ran with the add-in loaded in `20261229-085148-indexed-44e9dd5757ab` and
`20261229-130551-unindexed-f21f271c0d61`, both on LTSC 2024. On LTSC 2021 `20261230-004027-unindexed-5c1a9363f7af` ran those of
the text, the objects, the files, the format, the update and the pane: 69 tests, 4 red. After the repairs every test of the
draft edits (`LiveDraftEditTests`) passed in `20261230-013420-indexed-5190f868db83` on LTSC 2024 and in
`20261230-013424-unindexed-5190f868db83` on LTSC 2021, and every one of the pane (`LivePaneTests`) in
`20261230-030401-indexed-f8dd399624f0`, its low window in `20261230-032518-indexed-0e60d068695b`, and in
`20261230-030401-unindexed-f8dd399624f0`, but for the replies in the reading pane (below). What the red ones showed, on LTSC
2024 where no other is named, most of it measured with code that was never merged:

* **Drawings that float beside the text** (`20261229-162348-indexed-c9a177258f16`, `20261229-201339-indexed-6e0cc11056ed` and
  `20261229-201340-unindexed-6e0cc11056ed`). `update_draft` opens the draft unseen. Word has the drawings there, and says how
  many there are, where each is anchored and how large it is. A range's own list of them, `ShapeRange`, is empty, though, and
  by that list every update lost them. And their `Type` is refused, with 0x80004005, so to `update_draft` a picture that floats
  is a drawing, `[[drawing:1]]`, where the pane says `[[picture:1]]`; on LTSC 2021 too (`20261230-013424-unindexed-5190f868db83`).
* **Their order** (`20261230-004022-indexed-5c1a9363f7af`, and on LTSC 2021 `20261230-004027-unindexed-5c1a9363f7af`). An arrow and
  a text box, in that order in one paragraph, came back from the saved mail the other way round, on both versions. So the
  `[[drawing:1 80x40]]` of one answer was `[[drawing:2 80x40]]` to the next call. A floating drawing is found by its size too
  since then (`ObjectTokens.IndexOf`), which the live test of a drawing and that of a picture hold.
* **Two tables that touch** (`20261229-162348-indexed-c9a177258f16`). Word keeps them apart with a paragraph that
  is hidden and that `Range.Text` leaves out. Text written there is hidden too, unless it is made visible, which OutlookAI now
  does. Seven kinds of rewrite, each written as the pane does and as `update_draft` does, all came out right.
* **A reply in the reading pane** (the same run, `20261229-130037-indexed-4150399a775b`,
  `20261229-184543-indexed-9196324281ba` and `20261229-184544-unindexed-9196324281ba`). On both kinds of test guest Outlook opens a
  reply in a window of its own: for a plain and an HTML mail, with the ribbon's Reply, with Ctrl+R and with the button pressed
  as a screen reader presses it; with the window small, large and without its folder list; on 1024x768 and on 1920x1080;
  without the add-ins that a user can switch off, OutlookAI's among them; and with `DisableReadingPaneCompose` at 0, which
  neither the user's settings nor a policy holds; on LTSC 2021 with the ribbon's Reply
  (`20261230-004027-unindexed-5c1a9363f7af`). Why is not known. So the two tests of such a reply say NOT RUN there, and check 3
  of `Docs/release-manual-checks.md` has it.
* **An Outlook that ends** needs 1 to 7 s after its last window has gone (10 of 10 in `20261229-130037-indexed-4150399a775b`).
  A call in that time starts a new Outlook, unseen, because a tool that needs Outlook starts it. `OutlookExit_...` waited 120
  s for one that it had started so; it now gives Outlook the time first.
* **A low window** (`20261230-013424-unindexed-5190f868db83`). On the guest's 1024x768 screen Outlook LTSC 2021 opens a mail in a
  window of 768x519, and "Edit selection only" is then below the edge of a pane 305 pixels high, which scrolls. The test
  scrolls to a button before it clicks it, by the message of the pane's scroll bar. What a person has there was tried with a real
  wheel and the Tab key (`InALowWindow_TheWheelAndTheTabKeyReachWhatIsBelowThePanesEdge`). Tab brings the button into view, and
  so did the wheel over a button and over the pane's edge. Over the empty instruction box nothing moved
  (`20261230-024901-unindexed-53c19e90c436`): the box kept the wheel. That was a fault of the product; the box passes it on now,
  on both versions in the runs above. A box with more lines than it shows scrolls itself.
* **The run's own keys.** Windows keeps the time of the last key by `GetTickCount`, and .NET 11's `Environment.TickCount` is up to
  16 ms ahead of that (measured on .NET 11.0.1, 2026-12-30). So a key the run sent looked like a person's, and
  `OutlookExit_...` stood aside for somebody who was not there. `TestInput` times what it sends by Windows' clock now.

**What it does not do.** The read-back counts recipients and does not compare them. A reply started in another mail
program has that program's mark on the quoted mail and not Outlook's, so `update_draft` and the pane refuse a new text there.
Once a person typed in such a draft, saved or not, its HTML is Word's: `divRplyFwdMsg`, the mark of Outlook's apps, is still
in it, and `gmail_quote` and `type="cite"` are gone, but the `<blockquote>` of Gmail, Thunderbird and Apple Mail is there
(`20261229-121901-indexed-7c49bea94884` and `20261229-121901-unindexed-7c49bea94884`, LTSC 2024 and 2021, measuring code
7c49bea9, never merged; the mailbox's copy and the window answered the same at every step). So under a title like "Re:" or
"Fwd:" a `<blockquote>` counts as the quoted mail (`UnmarkedDraft.IsQuotedByAnotherProgram`). With that rule the live test of
such replies passed on LTSC 2021, where the one before it, which asked for In-Reply-To in place of the title, had failed for a
Gmail reply whose window was closed (`20261229-143604-unindexed-5452391df3c9`). What is left:

* A new text takes the place of the quoted mail where nothing shows it: no mark, no `<blockquote>`, and in plain text no line
  that begins with ">". That is a Gmail forward too, which has no `<blockquote>`, once somebody typed in it.
* A reply of Outlook's own from which the quoted mail was taken out, and whose text has a quotation, is refused although
  nothing would be lost.

The read-back opens the saved draft in Outlook and says nothing about the form in which the mail leaves it.

**What Outlook does with a file it refuses** (`20261229-083124-unindexed-adea3da6eb50` on LTSC 2021 and
`20261229-083109-indexed-adea3da6eb50` on LTSC 2024, measuring code adea3da6, never merged; each file tried on a mail with
its window and without). One of 21, 40 or 120 MB: "The file you're attaching is bigger than the server allows", the mail
keeps the files it had, and `Save` works. One whose last quarter another program has locked: "Cannot find this file.
Verify the path and file name are correct", the mail then counts an attachment that cannot be read or removed, and every
`Save` fails with 0x80070002. So `DraftAttachments.Validate` reads each file to its end before a draft is made.

### 4.23 Windows' own updates, and the test account's mail kept whole - `OutlookAI-Exchange`, from 2026-12-30

**Why this section exists.** On 2026-12-30 Windows restarted the Exchange VM 42 minutes into the tests of a whole live
run, which ended as not tested. Its system log says how: 04:48 the monthly update KB5132061 began to install, 05:13:46
`MoUsoCoreWorker.exe` asked for the restart "on behalf of SYSTEM", 05:16:56 the machine went down. The policy of the
build-out was in force - `NoAutoUpdate` 0, `AUOptions` 4, `NoAutoRebootWithLoggedOnUsers` 1 - and somebody was logged on.

**What Windows went by was its active hours**, 11 to 5 there: the restart came 14 minutes after they ended. Microsoft
says of Windows 11 that the older policies for deadlines and automatic restarts do not apply to it
([restarts](https://learn.microsoft.com/en-us/windows/deployment/update/waas-restart)), and others met the same on 25H2
([Q&A](https://learn.microsoft.com/en-us/answers/questions/5916635/windows-11-25h2-forces-automatic-reboot-during-act)).
Active hours cover 18 of 24 hours at most, so they protect no run at night, and they stop no installation.

**What holds is Windows' own pause**, the one in Settings. Microsoft: "Updates that might require a restart won't be
downloaded or installed until the pause ends", "Your device won't restart automatically to finish installation of the
updates until the pause ends", and "If updates are in progress when you pause updates, those updates are canceled"
([pause](https://support.microsoft.com/en-us/windows/deployment/updates-lifecycle/pause-updates-in-windows)). 35 days is
the longest. `guest/Set-WindowsUpdates.ps1 -Pause` writes the six values Settings writes, and waits until Windows itself
says that it is paused since that moment, in `PausedQualityStatus` and `PausedFeatureStatus`, which Microsoft documents
([status](https://learn.microsoft.com/en-us/windows/deployment/update/waas-configure-wufb)); it took under ten seconds.

**It leaves the Microsoft Store alone, and so `-Pause` switches that off too**, since 2026-12-31, by the policy Microsoft
documents for it ([AutoDownload](https://learn.microsoft.com/en-us/windows/client-management/mdm/policy-csp-applicationmanagement#allowappstoreautoupdate)).
On a machine built that day twelve updates of the Store's apps began at once, as Outlook was started for the first time,
and Outlook's window did not come within 90 seconds. With the policy set, the same step from the same checkpoint had none
of them, and Outlook's window came. What Windows still fetched there in spite of the pause was the update of the version
it already had, KB5079473 (26200.8037), 4.5 GB: it takes room on the disk and changes nothing.

**What was seen of it, by the machine's event log**, both from `CP-11-OFFICE-REARMED-2`, on 2026-12-30:

| | Not paused: the run that was cut off | Paused 11 s after the restore, no run |
| --- | --- | --- |
| Watched | 53 minutes | 91 minutes |
| Windows' own updates | the .NET update KB5127690 began 7 s after the restore; KB5132061 after 3 minutes and again after 25 | none, though both and newer ones were waiting |
| Restarts by Windows | one, 49 minutes after the restore | none, though the active hours had ended before it began |
| Defender | its signatures and its platform, both from Windows' own scan | the same two |
| The Store's apps, before the policy for them | two | the same two |
| Windows afterwards | 26200.9974 | 26200.8037, as in the checkpoint |

A search through the Windows Update Agent says the same from the other side: paused, it offered only a definition update
and a driver nobody had asked for; unpaused, on the same machine, the monthly update, the .NET one and the next version of
Windows. **The same 91 minutes without the pause were not measured to the end:** twice this machine, unpaused, began no
update by itself for 8 and for 25 minutes, so that none came during the pause does not by itself show that the pause held
it. Nor was a pause measured over an installation that was under way; that it cancels one is Microsoft's word.

**So every run on this VM pauses first.** `host/Invoke-LiveTierOnGuest.ps1` does it as its first work on the machine, for
35 days from that moment, and stops as not tested when Windows does not say that it is paused. The pause stays after the
run. The summary's `updates` line says until when it holds, and what the event log says of the run itself: none of Windows'
own updates and no restart, or WINDOWS DID NOT KEEP STILL ALL THE SAME with the time and the name of each. summary.json's
`windowsUpdates` has the same.

**The one moment for updates.** The machine runs only while a run uses it, so paused it would never get any, and the
maintainer's condition is that Windows' own updates stay on (Q111). One call updates it to the end:

```
pwsh -File Testbed/host/Invoke-LiveTierOnGuest.ps1 -VMName OutlookAI-Exchange <commit> -Checkpoint <the newest checkpoint> -UpdateWindows -GreenCheckpoint <the next one's name> -FilterSuffix '&Writes=Nothing'
```

It restores the checkpoint, restarts Windows with Outlook closed, takes the pause off, and installs all that Windows would
install by itself (`Set-WindowsUpdates.ps1 -Install`, through the Windows Update Agent), with a restart after each round,
until nothing is left. Then it pauses again and goes on as any run from a checkpoint: Outlook's data files and the search
index made anew, both accounts signed in, Office's licence read, the tests that write nothing, and the new checkpoint when all of that is green.
Record that checkpoint in `Testbed/testbed.json` and in the runner.

**It comes again** when the summary's `updates` line says DUE, 35 days after the last update, and before every new
checkpoint of this VM - next with Office's last re-arm, between 2027-01-10 and 2027-01-13 (section 4.4a, TODO.md).

**Windows is held at 25H2**, decided on the maintainer's behalf on 2026-12-30. Unpaused, Windows offered this machine its
next version, 26H2, as an automatic update, and everything measured here was measured on 25H2. `-Install` therefore sets
the documented policy for it
([TargetReleaseVersion](https://learn.microsoft.com/en-us/windows/client-management/mdm/policy-csp-update#targetreleaseversion)):
under `HKLM\SOFTWARE\Policies\Microsoft\Windows\WindowsUpdate`, `TargetReleaseVersion` 1, `ProductVersion` "Windows 11"
and `TargetReleaseVersionInfo` "25H2". Security updates of 25H2 keep coming until Microsoft ends its support. To let go of
it, remove those three values and take the three lines that set them out of the script.

**No other test machine can be hit**: the Exchange VM is the only one whose network adapter is connected to anything
(`Get-VMNetworkAdapter -VMName OutlookAI-*`, 2026-12-30: one of nine), and Windows Update has nothing to install from
without a network.

**The moment of 2026-12-30**, `20261230-082138-exchange-4316b04533ab`, from `CP-11-OFFICE-REARMED-2` (57 minutes in all, the
updates 42 of them):

| Round | What went in | Windows after it |
| --- | --- | --- |
| 1 | the .NET update KB5127690, the November update KB5132061, the malware removal tool KB890830, the Windows Security platform KB5007651, Defender's signatures | 26200.9974 |
| 2 | the .NET update KB5137282, the December update KB5143579, Defender's signatures | 26200.10251 |
| 3 | nothing left; 26H2 was not offered | 26200.10251 |

The restart after round 1 took 5 minutes. Afterwards Outlook started not elevated and without the activation wizard, both
accounts were signed in as before, every indexed mailbox had its one root, and the licence read as before: the grace to
2027-01-14, one re-arm left. No sign-in and no re-arm was used. Of the 32 tests that write nothing 31 were green, the
search tests among them. The red one, `LiveMailServiceTests.Thread_IndexPath_AndComFallback`, asked for one conversation a
moment after the index was made anew and got it from Outlook alone, where it wants the index's answer beside it; it now asks
for the next one 20 seconds later. The runner takes a checkpoint of a green run alone, so `CP-12-WINDOWS-UPDATED` was taken
by hand from the state the run rested on: 2026-12-30T08:19:54Z, saved, Outlook closed, the updates paused, the test account's
period its own one year. `CP-11-OFFICE-REARMED-2` stays as it was.

**The first whole tier from that checkpoint**, `20261230-092017-exchange-b1e5a59515c9`, took 68 minutes, 55 of them tests. By
the event log none of Windows' own updates began and Windows did not restart; one update of the Store's went in. 207 of 213
were green, no artifact was left, and the mail of the run that was cut off was swept with it. The six red ones:

- Four met a search or a conversation that was held back once, for mail on the server that is not on this PC yet: a draft
  or a folder that a test had just deleted here was still on the server. The answer says how the same call goes through, and
  the tests took it for final. They send the call again now, with the code of that answer (`T2/LiveSearches.cs`).
- `LiveDeliveryReportTests` handed its reports to the mail server that only the test guests have. Here it reads the report
  made on this PC alone, and says so.
- `LiveFolderNameEncodingTests` moved a mail out of a folder, and Outlook answered with an error of its own, `0x80040119`
  (MAPI_E_EXTENDED_ERROR). 120 more of those moves on the same machine went well (`20261230-103622-exchange-547ea178bc0b`), so
  why is not known. The answer to a move that failed says since then whether the mail is still in its folder.
  `LiveMoveArchiveTests` has a real Outlook refuse a move for that, by a cancel to the folder's `BeforeItemMove` event: the
  move then fails with `0x80004004`, and the mail stays where it is with the same ID (`20261230-120312-exchange-04d77fb2c30a`).

**The test account keeps all its mail while tests run.** The same run showed a second thing: a search refuses a mailbox
of which Outlook keeps only part on the PC, and the test account's "Download email for the past" is one year. About twenty
of the run's 24 failures were that refusal. The checkpoint keeps the one year, because the maintainer's permission for this
setting is for a measurement that is undone afterwards (2026-11-17). So the runner writes All while Outlook is closed, with
`guest/Measure-OfflineWindow.ps1 -Step WritePair`, which writes only in the section that carries the test account's address
and says whether every other account's setting is as it was, or the run stops. On every way out of the run it restarts
Windows, which closes Outlook, and writes the old period back; when that fails it restores the checkpoint. The summary's
`period` line says which. The machine rests with Outlook closed since then, and the next run starts it. A run that is killed
does none of this, and the next one finds All where it expects the account's own period, and says to give `-Checkpoint`.

**A folder that was deleted can come back.** `LiveFolderIdentityTests` renames, moves and deletes a test folder within
seconds and makes one of the same name again. In `20261230-114141-exchange-846dcde925ba` the deleted folder itself stood at
its old place under its old name when the test came to that, and in one of six more rounds it had left Deleted Items a
second later. Likely Outlook put back what the server still had; it says nothing of it. The test deletes such a folder again
before it makes a new one.

### 4.24 The settings an earlier OutlookAI locked unlock when Outlook starts - `OutlookAI-Exchange` (question 293)

**Why this section exists.** OutlookAI 3.0.0.319 to 3.1.0.325 wrote its Cached Mode settings as a policy, which holds every
account at all mail whatever the account's own settings say. The add-in takes that policy away once Outlook has started
(`McpServer/OutlookAI.Core/AddIn/EarlierPolicyRemoval.cs`), after it has given every account the policy's values as its own. If
it left out an account whose own setting is shorter, Outlook would take that account's older mail off the PC, where OutlookAI
searches it. So the whole way is run once in a real Outlook with the add-in on.

**The run**, one call:

```
pwsh -File Testbed/host/Invoke-LiveTierOnGuest.ps1 -VMName OutlookAI-Exchange <commit> -EarlierPolicy -Checkpoint <the newest checkpoint>
```

**The real mailbox is not open in Outlook while anything is changed, and none of its settings are there to be changed.** The
add-in sets every account of every profile, by itself, at an Outlook start. An Outlook that opened the real mailbox at all mail
would fetch all of it, and with AutoArchive on it could move what it fetched off the server. So:

1. The run starts from the named checkpoint and goes back to it on every path, and is refused without `-Checkpoint`. The
   checkpoint was taken with the VM's own profile: nothing is changed before the runner has restarted Windows, nor after the
   checkpoint is back.
2. AutoArchive and "Empty Deleted Items folders when exiting Outlook" are read first, the user's own and both kinds of
   policy (`guest\mail-takers-1.log`). Outlook keeps both for the user and not for a profile. One that is on, or that could
   not be read, stops the run before anything is changed. They are read again before the policy is written.
3. The tested commit's add-in is installed over the checkpoint's, as `-WithAddIn` does on the other guests. The profile
   `OutlookAI-Policy` is made with the test account alone, by the sign-in of section 4.21, and is the only one any Outlook opens
   from then on. The add-in is on for that sign-in, where it finds no policy, and then turned off.
4. The VM's own profile, `Outlook`, is deleted from the registry until the checkpoint brings it back, and `OutlookAI-Policy` is
   copied, so that the add-in still has two profiles to go through (`guest\earlier-policy.log`). The runner then writes the five
   policy values and their records as the earlier OutlookAI did, with the right to change them for the user.
5. The settings name the test account alone, with `machineProfile` `ExchangeGuest` (`New-LiveTestSettings.ps1
   -TestAccountAlone`): every write in a mailbox is refused, and the count tripwire watches the test account itself.

**The test.** It gives the account three days and no shared folders as its own settings in both profiles, restarts Outlook under
the policy with the add-in still off, and writes down what Account Settings show there and what the folders hold. It turns the add-in on
and restarts Outlook. No policy value may be left then, and at the first one that is gone both accounts already have to say all
mail and shared folders. After one more restart, which clears the add-in's request for one, Account Settings have to show the
same, and five minutes later no folder may hold fewer mails. Mail that goes, goes sooner:
set to three days, the test account had lost all twelve older mails of `T2/LiveOlderMailTests` within a minute, the restart
included (`20261229-124522-exchange-88d46e434615`). Nothing is put back at the end, because the checkpoint is. The next run has
to name `-Checkpoint` in any case: a restored `.ost` is older than the server.

**What it cannot show.** The test account holds little mail older than three days, and only that could leave the PC: the test
writes how many it found, and fails when there is none. It does not make older mails itself. With the test account writable and
alone in its profile the count tripwire has nothing it can fail on, and refuses the run (`20261231-013235-exchange-cfc0f10c09f4`,
which had changed no mail by then). Making them in a run before it, as section 4.21 does, would leave tagged mails between two
runs, which rule 4 of AGENTS.md's mailbox rules is against. Nobody shares a mailbox with the test account, so of shared folders
only the setting is seen. What Account Settings show under a policy is written down and not required. Past Office's grace
(section 4.4a) the runner takes only tests marked `Writes=Nothing`, and this one is not.

**The runs.**

| Run | Commit | Outcome |
|---|---|---|
| `20261230-034631-exchange-f977b6654e79` | `696a6487`, from `CP-11-OFFICE-REARMED-2` | passed, in 13 minutes, when a button in OutlookAI Settings took the policy away instead of the start. Under the policy Outlook's Account Settings showed All and shared folders On, though the account's own settings said three days and Off. After the button and a restart they showed All and On again, and five minutes later no folder held fewer mails. Two mails were older than three days |
| `20261231-021300-exchange-ce59a5224591` | `7b005cf9`, from `CP-12-WINDOWS-UPDATED` | passed, in 15 minutes. Locked and with the add-in off, Account Settings showed All and shared folders On, though the account's own settings said three days and Off. Outlook started with the add-in on: all five values were gone, at the first of them both profiles' accounts already said All and On, and a restart was asked for. After it the request was gone, Account Settings showed All and On, and five minutes later no folder held fewer mails. The account held 59 items, two of them older than three days, and both stayed |

### 4.25 The pane of a draft that opens behind another program - the Outlook guests, 2026-12-31

In `20261230-100802-indexed-50a9d0f345b7` a draft that Outlook showed had no AI pane for three minutes, in a fresh Outlook
with the add-in connected. It was no slow machine. The add-in made the pane when Outlook raised the inspector's `Activate`
event, and for some windows that event never comes. An add-in that wrote each event down (`b7ed9547bfcd`, not kept) showed
when, on Office LTSC 2024:

- Outlook shows the next mail in the window of the last one, with the same window handle.
- When a mail's window closes while another program is in front, it stays the active window of Outlook's own thread. The
  mail that opens there next, also behind that program, gets `NewInspector` and no `Activate`. `Inspector.Activate()` does
  not raise it, and neither does a person who comes to the window: no pane within 20 s of either
  (`20261230-113331-indexed-b7ed9547bfcd`, `20261230-113351-indexed-b7ed9547bfcd`).
- A draft that comes to the front as it opens gets the event, so does the first one behind another program, and so does
  the next mail once Outlook has been in front in between.

So it takes a draft that closes while the person works in another program, because the AI throws it away or sends it, and
a next one that opens while he still does. In the run that failed nobody was at the machine, and the desktop had been in
front since an Outlook without a window ran there.

Since then `PaneForNewWindow` (`Core/AddIn`) decides when a new window gets its pane: at Outlook's word, or when a look
twice a second finds the window on the screen. `LivePaneTests.DraftsThatOpenBehindAnotherProgram_HaveTheirPane` holds a
window of its own in front and has the mail server open the drafts; it fails when a draft takes the front, because it
would prove nothing then. The first one did after the tests that click in Outlook (`20261231-012831-indexed-1fd0f06ec0aa`):
Windows lets the program that had the last click come to the front. So the test's window keeps the others from it with
`LockSetForegroundWindow`. The runs, each right after a test that clicks:

| Office | The add-in as it was | With the repair |
|---|---|---|
| LTSC 2024 | the next draft had no pane in 120 s (`20261231-025822-indexed-3d562e56d7e6`) | after 0.33 s (`20261231-025751-unindexed-c2eb8114548e`) |
| LTSC 2021 | the next draft had no pane in 120 s (`20261231-025924-unindexed-3d562e56d7e6`) | after 0.33 s (`20261231-025853-unindexed-c2eb8114548e`) |

A draft that the AI changes in its open window keeps its pane, also with the add-in as it was. The three tests of the run that
failed pass in the same order (`20261231-013109-indexed-1fd0f06ec0aa`), and so do the other 17 of the pane on both versions
(`20261231-021014-indexed-234406319814`, `20261231-013008-unindexed-1fd0f06ec0aa`), one of which leaves a reply in the reading
pane to a person, as before.

### 4.26 Contacts in two mailboxes - the two offline Outlook guests, 2026-12-31 (question 291)

**What was measured first**, by `LiveContactMeasurementTests` K_, L_ and M_ on `OutlookAI-Unindexed`, Outlook 16.0.0.17932,
between the hub and the identity mailbox, two data files in one profile (`20261231-011625-unindexed-67ab06786941`, 5 of 5,
and K_ with more histories in `20261231-025336-unindexed-6b3010802431`; nothing left behind in either):

| What was done | What Outlook does |
| --- | --- |
| a contact with a birthday and an anniversary moved to the other mailbox | both appointments stay in the first calendar, and the contact there still holds their IDs. Its old ID opens nothing, and every field, the picture and the notes are as they were |
| moved back and there again, with days it had at its first save | nothing more: two appointments, in the first calendar |
| moved back and there again, with days that were set after its first save | one more appointment for each day at every move, in the calendar of the mailbox it is moved out of, and the contact holds that one's ID from then on. After four moves there were eight |
| the days emptied while their appointments are in the other calendar | with days from the first save, the appointments go to Deleted Items of their mailbox. With days set later they stay, and the contact no longer holds their IDs |
| a birthday set on a contact that has none | the appointment is made in the calendar of the mailbox the contact is in |
| a group with a contact as member moved, and the contact changed, moved and deleted | nothing in the group changes: it holds a name and an address |
| a move refused by a program (`BeforeItemMove` cancelled), in the mailbox or to the other | `0x80004004`, and the contact is where it was, with the same ID, once |
| a move whose target folder is deleted for good on the way | `0x8004010A`, and the same |

So another chat's note that a move adds a birthday each time (`Docs/research/contacts.md`) holds for days that were set later,
between mailboxes, from the second move on. A save adds none, and neither does a move within a mailbox.

**What OutlookAI does with that**: `ContactWork.KeepDays` empties both days of a contact that came to another mailbox
and sets them again, so Outlook makes them in the calendar there, and then deletes the old ones by their IDs, to Deleted
Items. The first version left the deleting to Outlook, and both guests showed that it does not do it on the way back
(`20261231-020249-unindexed-dc8c44b32f34`, `20261231-020251-indexed-dc8c44b32f34`). When a person moved the contact in
Outlook before, what that move left in the first calendar stays there: another contact can hold the same ID, as
Outlook's own copy of one does. A move or a delete that fails is settled by where the contact is seen after it, with the
code that does so for mail.

**What proves it**: `LiveContactToolsTests.TwoMailboxes.cs`, seven tests through the tools' own service, each of which counts
what Contacts, Calendar and Deleted Items of every mailbox a test may write in hold, before and after. With the add-in
installed, all of `LiveContactToolsTests` is green on both guests and leaves nothing behind: 18 of 18 on the indexed one
(`20261231-030625-indexed-e8110a57cdb3`), and 17 of 17 on the unindexed one, which has no index for the eighteenth
(`20261231-030624-unindexed-e8110a57cdb3`).

Not measured: any of this on an Exchange mailbox, where no test contact has a birthday (AGENTS.md, Mailbox Safety, rule 10);
and a move that leaves the contact in both mailboxes, which no refusal here brought about. The answer for that is held by a
stand-in for Outlook alone (`T1/ContactWorkTests`).

### 4.27 A click from another program that Outlook's main window took - the unindexed Outlook guests, 2026-12-31

`LivePaneTests.ARequestEndsWithStop_WithAFailure_OrWithItsDraft_AndANewDraftAsksBeforeItReplacesOne` clicks "Draft new email" in
a draft while another program is in front, and waits for the question on the button. Twice that day, in a whole live tier with
the add-in, the question never came: on Office LTSC 2024 (`20261231-065346-unindexed-fba39b957138`) and on Office LTSC 2021
(`20261231-144334-unindexed-3773e7d45fd7`). The whole tiers of the day before had passed on both. The first of the two had no
record of its click; the second had one, and it shows what the next paragraph tells.

**What becomes of the click.** `20261231-163553-unindexed-affd4733e885`, on Office LTSC 2021, ran the tests that come before it
and then the click twenty times, with an add-in that wrote down every message Outlook's windows got (kept on no branch). The
first click was lost and the other nineteen were taken. In every one Windows asks the button whether the click may go on, the
button says yes, and the draft's window comes to the front. Windows then tells each window of Outlook that Outlook is the active
program (`WM_ACTIVATEAPP`). In the lost one, and only there, Outlook's main window answers that message by making itself the
active window. It comes over the draft in the same millisecond, the mail list gets the keyboard, and the mouse is let go over
the main window. The press never reaches the button. In that run it happened at the first return to Outlook and at none of the
nineteen after it.

By the code and by that trace, nothing in the pane, the add-in or the mail server asks for the main window at that moment, and
it takes any button of a draft the same way, Outlook's own included.

**Two tests set the main window up for it; what in them does is not found.** `20261231-195757-unindexed-fe10f2e60f80`, on Office
LTSC 2024, ran the tests that come before the click and put a draft, another program and a click on the draft behind each of 60
(on no branch). The main window took the click after two of them,
`LiveUiSearchBackendTests.FlippingUserHiveValue_DrivesAdviceAndHealthField_BothStates` and
`LiveShowMeTests.ShowSearchResults_ScopeFeatureTest_AndHubScopedScreenshot`, and after none of the other 58. Those two show search
results in the main window more than once and end the search with Outlook's own `ClearSearch`, which no code of OutlookAI's but the
tests calls. The steps by themselves lost nothing: in the table's last row, results shown once, shown twice, left for a folder,
ended with `ClearSearch` or with Esc on the keyboard, and `ClearSearch` without a search. That run waited 1.5 s after every search
and had an index; the second of the two tests ends its first searches after 0.4 s, and both ran without an index. So a search
that is ended while it still runs is the next thing to measure. Both tests also ran before the click in the two whole tiers that
passed, and why the click was taken there is not known.

Each row is a draft, another program in front of it and a click on the draft, after what the row names. None lost a click.

| Run, on Office LTSC 2024 | What came before the click | Clicks |
|---|---|---|
| `20261231-082631-unindexed-8059b5fd1baf` | a failed request, 0.05 or 0.5 s with the other program in front, the processors busy in 170 of them | 410 |
| `20261231-101842-unindexed-d9916ad3dcdb` | the six tests before it, then the test's own steps, over and over | 60 |
| `20261231-171642-unindexed-d6e9a04c07ee` | `goto_folder`, `show_search_results`, Outlook's own `Activate` and `Display` on the main window and on the draft | 28 |
| `20261231-183343-unindexed-b0089e943044` | a draft made through its own window, hidden the old way and the new one (below) | 48 |
| `20261231-192047-unindexed-1c6ec8217785` | a contact moved to another mailbox and back, a move and an archive that Outlook refuses, a move it makes | 26 |
| `20261231-203045-indexed-eea3dc1762b5` | an Outlook search, shown and ended in the ways above | 28 |

For a person it would need Outlook's main window open, a draft in front of it and another program in front of both; they would
see the main window come up and have to click the draft again. Whether a person's own search sets it up is not known.

**The test tells the case apart.** `ClickFromAnotherProgram` writes down, for every click, which of Outlook's windows got the
mouse and the keyboard, what came to the front, what the pane says, what stands at the place of the click and how many requests
reached the stand-in. When Outlook's main window is in front in place of the question, it writes that as such, brings the draft
back and clicks once more, and that click has to count. A click that is lost with the draft in front still fails the test: that
would be the pane's.

**A fault of ours that came out beside it.** When Outlook refuses a draft's editor, `ComposeSurface.PromoteForWordEditor`
activates the draft's own window and hides it again. It hid it with `ShowWindow` from the mail server's process, and Windows then
leaves the hidden window the active one, in front and with the keyboard on nothing, while Outlook's main window is what a person
sees. `ShowWindowAsync` has Outlook's own thread hide it, and the main window is active again. Measured with the main window in
front, before and after: keyboard on nothing 5 of 5, in the mail list 6 of 6 (`20261231-183343-unindexed-b0089e943044`,
`20261231-192047-unindexed-1c6ec8217785`, `20261231-193624-unindexed-f5636c622b0e`). With another program in front, that program
kept the front and the keyboard either way, 6 of 6 each, in an Outlook with its window and in one without. It is not what
loses the click: the 48 clicks after it, in the table, were all taken. `LiveDraftAsAskedTests.InAnOutlookThatRefusedAnEditorWhileItsWindowShows_ThatWindowHasTheKeyboardAgainAfterTheDraft` holds
the repair.

## 5. Which tests are in which bucket, and how to find out

The classification is **two traits on the test itself**, not a list in a document that can drift -
and not three traits either. It used to be three, and the third one was the problem.

* **`Category=Live`** means "this test needs a mailbox". It is the gate of the non-live run on
  the build VM, `OutlookAI-Build`, which has no Outlook at all - as GitHub's runners had none
  while CI existed (until 2026-10-03).
* **`Requires`** says *what of a machine* the test needs, from one closed vocabulary, declared
  **per method**. Nothing else is declared: which bucket a test is in is a question asked of
  `Requires` at filter time.

**And one trait that is not a bucket: `Writes=Nothing` (Q74, 2026-10-03).** It says what a test DOES to
the machine - nothing: no mail item or folder, no signature, no registry value, nothing on the
user's screen - declared **per method**, with that one value, and absence meaning "may write". It
is not the retired third axis come back: that one restated `Requires` by hand and could only drift,
while this one cannot be derived from `Requires` at all, and it is not trusted either -
`T1/ReadOnlyLiveTestTests` walks the compiled code of every carrier, its fixtures included, and
fails the build on any way it can reach a write. It existed for one machine: the Exchange test VM
(section 4.4) ran only live tests that need an Exchange profile AND carry `Writes=Nothing`, and every
test needing Exchange had to carry it. Until Q116 (a), 2026-10-03, the machine was the maintainer's
workstation, which runs no live test now. That read-only run is still `Testbed/README.md` section 4e,
for a settings file declaring `ExchangeGuest`; its filter, derived in
`McpServer/OutlookAI.McpServer.Tests/T2/LiveRunFilters.cs` and pinned there and here, is:

`Category=Live&Writes=Nothing&Requires=CachedExchange&Requires!=DelegateStore`

- the cached-Exchange carriers, and none that needs a delegate store: those run in the VM's second
Outlook profile (section 4.21). Fifty-four live tests carried the trait on the morning of 2026-10-03; seven of them
needed Exchange, and those seven were the workstation run.

**Since 2026-10-08 the Exchange VM writes - in its dedicated test account (section 4.4a).** Its run
selects every live test it has the capabilities for, read and write:

`Category=Live&Requires!=LocalSignatures&Requires!=DelegateStore&Requires!=GeneratedPopulation&Requires!=IdentityAccount&Requires!=ProbePopulation&Requires!=PstStore&Requires!=ConfirmedLeftover&Requires!=SharedMailbox`

and only a test that needs a delegate store must still carry `Writes=Nothing`
(`EveryDelegateStoreTest_DeclaresWritesNothing`): a delegate or shared mailbox is read-only for every
test, on every machine. From 2026-11-17 to 2026-11-18 the runner narrowed it to the tests that write
nothing, `Category=Live&Requires!=LocalSignatures&Requires!=DelegateStore&Requires!=GeneratedPopulation&Requires!=IdentityAccount&Requires!=ProbePopulation&Requires!=PstStore&Requires!=ConfirmedLeftover&Requires!=SharedMailbox&Writes=Nothing`, because the VM's Office created no item past its activation grace; decision
206 (a) re-armed the grace, and a run past it is narrowed the same way with `-FilterSuffix
'&Writes=Nothing'` (section 4.4a).

**The three buckets, all computed:**

| Bucket | How it is selected | Size |
| --- | --- | --- |
| non-live (the build VM) | `--filter "Category!=Live"` | 2,226 cases |
| VM | `--filter "Category=Live&Requires!=DelegateStore&Requires!=CachedExchange"` | 121 |
| Exchange-only (the Exchange VM, section 4.4; the workstation before Q116 (a)) | `--filter "Category=Live&(Requires=DelegateStore\|Requires=CachedExchange)"` | 7 on the morning of 2026-10-03; 9 once section 4.4 added two |

**The vocabulary, all seventeen values.** Thirteen of them this VM can be given; two it cannot - both are
an Exchange profile. And three of the thirteen - `GeneratedPopulation` and `PstStore`, named 2026-10-08, and
`LocalSignatures`, named 2026-11-17 - are what the Exchange VM, in turn, does not have (section 4.4a).
The sixteenth, `ConfirmedLeftover` (2026-11-18), is no machine's: no derived filter selects it. The seventeenth,
`SharedMailbox` (2026-12-28), is a session's: the two runs of section 4.21 select it, and no other.

| Capability | What the machine must have |
| --- | --- |
| `OutlookInstance` | an Outlook to attach to, and nothing more specific. The floor: a live test that needs nothing else says this rather than saying nothing |
| `InteractiveDesktop` | a real desktop session - Outlook windows and screenshots cannot be driven from session 0. Declared only by tests that PUT SOMETHING ON SCREEN |
| `AddInRegistry` | the add-in installed and run once, so its tuning values exist |
| `LocalSignatures` | signatures written on the machine stay on it: no Outlook there carries a signature, or an account's default one, into a mailbox. Declared by every test that writes a signature or sets or reads an account's default. The PST guests have it; the Exchange VM lacks it: its Office LTSC 2024 does roam signatures wherever the testbed's connected-experience policies are not set (measured 2026-11-18, decision 194 (b); section 9), and no sweep would remove one from the mailbox |
| `SearchIndex` | a populated Windows Search index - Corpus A |
| `MailAccount` | a mail account rather than a bare PST - the dummy account |
| `Transport` | mail that actually goes out and comes back - the local sink |
| `MultipleStores` | more than one store mounted - all three |
| `IdentityAccount` | a second mail account the write allowlist grants an identity draft in - a non-hub primary left OUT of `bystanderStoreDisplayNames`. **The three-store floor in section 1.3 does not have one** and the tests naming it then prove nothing and say so; **section 2.8b builds one**, which is how a machine stops needing that announcement. Both states are real: 1.3 is the minimum that runs, 2.8b is what a complete guest has |
| `SmallHubStore` | a hub small enough that a paging assertion means something |
| `ProbePopulation` | the hand-curated population named in the settings file |
| `GeneratedPopulation` | the guests' GENERATED test data - the hub population and the corpus: nested folders that hold mail, attachments of every kind, mail over 100 KB, many senders, enough recent mail to sample. Named 2026-10-08, when the Exchange VM's empty test account met the thirteen tests that had silently assumed it |
| `PstStore` | a mailbox in a local .pst data file, whose ids and index names are a data file's - the PST halves of the decode, store-map and folder-id checks |
| `ConfirmedLeftover` | a tagged leftover in a bystander that the maintainer confirmed by its EntryID for removal - the one write a bystander ever gets (Q138, section 4.4a). Only the one-off `T2/LiveConfirmedLeftoverTests` declares it, and no derived filter selects it: it runs only when named, `-Filter 'Category=Live&Requires=ConfirmedLeftover'` |
| `SharedMailbox` | the Exchange VM's shared-mailbox session (section 4.21): its two runs, in two Outlook profiles, for which the live runner makes the second profile and its default signatures |
| **`DelegateStore`** | **a delegate/shared mailbox. One of the two capabilities no PST guest can be given; the Exchange VM has one in its second profile (section 4.21)** |
| **`CachedExchange`** | **a cached Exchange mailbox, whose entry ids are Exchange's 70-byte form. The other one (Q74 C1, 2026-10-03)** |

`Tools/Checks/check-pinned-constants.ps1` fails the build if any of those seventeen names stops
appearing in this file, so the table above is load-bearing text and not decoration.

**Why `DelegateStore` and `CachedExchange` are the only capabilities no PST guest can have.** A delegate/shared mailbox is
indexed with its folder hierarchy FLATTENED - an item in the delegate's `Archive/SomeFolder` is
published as `<host>/1/<delegate>/SomeFolder`, every intermediate folder dropped. A local PST
cannot be made to have that property, and faking it would manufacture confidence in the one area
this product has most often been surprised by. `CachedExchange` is the same kind of fact one level
down: a cached Exchange store's object model hands out 70-byte Exchange entry ids, so the 24-byte id
decoded from an index URL is REFUSED there, while on a PST those 24 bytes are the entry id itself and
should open. One check had both facts in it and could pass on neither kind of machine but one; it is
two halves now - `LiveDecodeVerifyTests.ShortDecodedId_IsRejectedByGetItemFromID_DiscoveryRecorded`
(`Requires=CachedExchange`, the Exchange VM) and `..._OpensAsTheItemItself_OnAPstStore` (the guests,
where it passes). The six capabilities that used to sit beside `DelegateStore`
(`SearchIndex`, `MailAccount`, `Transport`, `MultipleStores`, `SmallHubStore`, `ProbePopulation`)
stopped being production-only the moment this machine's shape was settled: sections 1 and 2 build
every one of them.

**The third axis is gone, and this is what it was.** A `LiveTier` trait held `Portable` or
`ProfileBound` and had to be kept in agreement with `Requires` by hand - a computed value
maintained manually, which is the exact drift `T1/LiveTierInventoryTests` exists to prevent. It
was paired with CLASS-level `Requires`, so a class read as the union of everything any one of its
methods needed. Between them they reported **96 tests that could not leave the maintainer's
machine**. Re-read method by method, the real floor is **six** - the six the production-only
filter selected then; seven since `CachedExchange` (Q74 C1) named the one more that could not leave. `LiveTierInventoryTests` now refuses the retired trait outright and refuses a
class-level `Requires`, so neither can come back quietly.

**The tier-3 correction, and the two mechanisms that hold it.** The T3 stdio classes spawn the
real server, which spawns a COM host, which attaches to whatever Outlook is on the machine - so
tests calling `outlook_health`, `list_accounts` or `search` were reaching a real mailbox from a
run filtered `Category!=Live`. They are now `ComHostSupervisionLiveTests`,
`OutlookAvailabilityLiveTests` and `OutlookHealthLiveToolShapeTests`, needing only
`OutlookInstance`: what they need is an Outlook, not *this* Outlook. Two mechanisms hold that,
both described in `McpServer/README.md`. `McpStdioClient` refuses to send a `tools/call` for
`outlook_health`, `list_accounts` or `list_folders` unless the test hands it a contact token, and
`LiveTierInventoryTests.EveryStdioTestReachingOutlook_DeclaresIt` reads that token back out of
the compiled IL, so a new method in an old class is caught as well as a new class. That pin now
also catches the opposite error - a live class that names one of those tools and *forgets* the
token, which throws on its first call, in a tier no CI run ever executes. Three classes were in
exactly that state.

`T1/LiveTierInventoryTests` enforces all of it in the non-live suite, together with the rule that every live
class sits in a registered collection.

---

## 6. What the guards do, and what to check afterwards

Six guards arm themselves; none needs remembering.

1. **Health preflight** (`LiveOutlookPreflight`). Asks Windows whether Outlook's UI thread is
   servicing its message queue before any COM call. Refuses the tier in milliseconds when it is
   not. Exists because a wedged Outlook once turned a live run into a 22-minute hang, and an
   aborted run skips its cleanup - which is how tagged items were left in a real mailbox.
2. **Store-count tripwire** (`LiveStoreCountTripwire`). Censuses every watched store before the
   first live collection and after the last. Fail-closed: no census, no live tier.
3. **Corpus freshness** (`LiveCorpusFreshness`). Refuses the tier when a measurement window the
   corpus is meant to fill now selects nothing. Reads the manifest, never the mailbox, so it can
   run before Outlook is started. Silent when the settings declare no corpus.
4. **Mail sink reachability** (`LiveMailSink`). TCP-probes both sink endpoints before anything
   is sent, and refuses when the profile's Outbox is not already empty - mail left queued by an
   earlier run is indistinguishable at teardown from mail this run failed to clean up. Silent
   when the settings declare no sink.
5. **Write allowlist** (`StoreWriteAllowlist`). A write aimed outside the hub throws instead of
   running.
6. **Signature snapshot** (`SignatureDirectorySnapshot`). SHA-256 before and after; the user's
   real signatures must be bit-identical.

**What to read in the output.**

* `[tripwire] live-test settings: machineProfile=..., stores=N, ..., corpus=..., mailSink=...` -
  the first line. If it names the wrong machine's settings, stop there.
* `[tripwire] watch soundness: N declared bystander(s), M store(s) this census can fail on,
  K watched store(s) the suite may still write to` - printed straight after the settings line.
  A run that prints it has at least one store the census can fail on: with none, the tier refuses
  before it touches Outlook (section 7).
* `[corpus] Freshness: OK - anchor ... Windows now/at-anchor: 7d=3,180/3,180, ...` The `now`
  side is what the tests will actually see. A window at zero is a refusal, not a warning.
* `[sink] submission 127.0.0.1:25 and retrieval 127.0.0.1:110 both answering.`
* `[tripwire] baseline: 3 stores, 21 mail folders, identified 8 folder(s)/312 item(s), 431 ms.`
  The identified count is what was walked ITEM BY ITEM, and it is the number that says how much
  of the guard is live. **Zero identified items means the guard can only see counts**, which
  means the bystander store is empty or the hub is the only store.
* `[tripwire] post-run census in T ms (identified ...); 0 failure(s), K note(s).` Notes are
  benign; failures throw.
* **`summary.txt`'s suite line says how many of the passed tests did their work** (2026-12-28), for example
  `203 passed (144 did their work, 53 NOT RUN, 6 PROVED NOTHING)`, and lists each reason below it with the tests
  that gave it; every name is in `summary.json`, under `notRun` and `provedNothing`. The runner reads the lines the
  next two bullets name from each test's own output in the TRX file. None of them changes the exit code.
* `NOT RUN:` - a test that did none of its work, because this run did not ask for it: a measurement that runs only
  when it is selected alone, the crash hunt, a comparison with a released server. It passes.
* `PROVED NOTHING:` - a test that ran but found no population to test. On a machine declaring
  `machineProfile: "Portable"`
  that is expected for the handful of tests that discover their own population; on a Production
  machine it throws instead. **Since 2026-09-27 (Q76) that handful includes `LiveStaleIndexRowTests`**
  when the delegate's folder tree does not list the probe folder nested at that moment, a
  delegate test and so in practice a refusal on a Production machine. It used to return green
  with a line that did not say so. (The four `LiveResumableScanTests` that were part of it went with
  the full scan on 2026-12-26, question 260.)
* **A non-empty Outbox fails `LiveDisconnectRecoveryTests` on every profile** - not a skip and
  not a `PROVED NOTHING:` (Q76, 2026-09-27). The test closes Outlook, which S7 forbids while
  anything is queued, and on a guest nothing but a test ever queues mail, so a count above zero
  there is residue that guard 4 above exists to refuse: find out what was not delivered before
  re-running. On a working profile it may be the user's own unsent mail. An unreadable count
  fails the same way. **Since 2026-10-03 (Q101) the Outbox and Inspector counts are taken before
  the test looks at windows at all**, so a run that starts with no Outlook window open is covered
  too - it used to make Outlook exit with neither count taken.
* **Since 2026-10-03 (Q101) the `PROVED NOTHING:` handful also includes** `T3/OutlookAvailabilityLiveTests`
  - its retry-guidance check whenever Outlook is healthy, and until 2026-12-28 its freshness contract
  when this machine's Windows Search index could not be reached at all (now a refusal, which that test
  asserts) - `T3/ComHostSupervisionLiveTests.NoComHostSurvivesTheServer`
  when no COM host was started (Outlook not running), `LiveUiSearchBackendTests` when a policy-hive
  `DisableServerAssistedSearch` overrides the value it flips, and `LiveHeadlessGuaranteeTests`' read
  and thread window checks when no hub hit opens or the one that did carries no conversation. Each
  used to pass green, most without a line. On a `Production` profile each now FAILS instead - and
  **read the first one before trusting a Production run**: the retry-guidance check can only run
  while Outlook is hung or cannot be started, so on a machine whose Outlook is healthy that test
  now fails by design. Its search test, `SearchAnswersOrIsRefused_AndNeverAnythingElse` since
  2026-12-28 (question 260), passes on an answer and on a refusal that carries its reason, and fails on
  every other error and on an answer that calls itself incomplete.
* **A search that is refused is asked again by `T2/LiveSearches`** (2026-12-28, question 260), after the
  seconds the refusal names and a few times at most, because the index needs some seconds for a mail a
  test has just made or moved. What is still refused then fails the test with the refusal's own text.
  **On the guest without an index every search over a mailbox with mail in it is refused**
  (`notInTheIndex` or `leftOutOfWindowsSearch`), and the live tests that run there assert exactly that;
  what needs an answer carries `Requires=SearchIndex` and does not run there.
* `SKIP (user protection):` - `LiveDisconnectRecoveryTests` standing aside for a person: recent
  keyboard or mouse input with Outlook windows open, an open Inspector, a window appearing while
  Outlook restarts headless, a second window beside the one the test opened, or the installer mutex
  already held (that one skips step 3b only). **Only on a `Production` profile** (Q101, 2026-10-03),
  where a real user may be at the keyboard. On a `Portable` profile - and on any profile value not
  yet classified - each of those FAILS, naming what it saw: nobody uses a test guest during a run, so
  the same state there is residue or interference, never a person.
* `COM leaf matches after N walk(s) over T s` - `LiveStaleIndexRowTests` re-walks the delegate folder
  tree every 15 s for up to five minutes before it refuses (Q101, 2026-10-03), because Exchange syncs
  that hierarchy lazily. A run that needed most of the five minutes is the evidence for moving the
  bound.

**And check that a verification happened at all.** A run that prints a `baseline` line and no
`post-run census` line did not compare anything.

**Afterwards, every time:** zero tagged artifacts across Drafts, Inbox, Sent Items, **Outbox**,
Deleted Items, the Sync Issues subtree, Contacts and Calendar; `0 failure(s)` from the post-run census; the
signature directory bit-identical; the Outbox empty.

---

## 7. The count tripwire: what to expect

The tripwire was rewritten on 2026-08-19. In the 286 live runs whose logs are kept (2026-10 to
2026-12, read 2026-12-28), each took one baseline and one post-run census, and none had a folder
that was listed item by item before the run and could only be counted after it. The one suspected
loss, on the Exchange VM on 2026-11-18, was censused twice more, 30 s apart, stayed, and failed the
run, as it should (section 4.4a).

**With one PST that is also the hub.** The tier refuses to start: `EnsureBaseline` throws `NO STORE
THIS CENSUS WATCHES CAN PRODUCE A FAILURE` before any census, because the hub is exempt and nothing
else is watched. That is why section 1.3 insists on a bystander.

**With the three-store layout.** Everything the guard decides happens on the bystander. Its
folders are inside both budgets, so each is walked item by item - the rewritten half of the
guard, exercised for real. Cost: a table row count per folder plus four late-bound property
reads per identified item, so well under a second against local PSTs. On the maintainer's
five-store profile it is a different number entirely and has never been measured.

**Two things to watch.**

* **The Junk folder may not be marked self-pruning.** The census marks volatile folders by
  asking the store for its default Deleted Items, Junk and sync-issue folders. A PST may refuse
  `GetDefaultFolder` for Junk, in which case a generator-made "Junk Email" folder is treated as
  ordinary and a decrease in it would FAIL rather than be noted. Nothing prunes it here, so this
  should stay theoretical - but if the tripwire ever fires on Junk, this is why.
  *(Corrected 2026-09-27: the mechanism is no longer this, and its premise was measured wrong. A
  PST does not refuse `GetDefaultFolder` for Junk - it CREATES the folder (measured on the guests'
  PSTs, 2026-09-24; section 4.1). Since Q84 (`17f9e02`, the same day) the census never calls it on a
  non-Exchange store: it marks Junk self-pruning only when the store's Inbox designates a Junk
  E-mail folder in `PR_ADDITIONAL_REN_ENTRYIDS` and that entry id opens
  (`McpServer/OutlookAI.Core/Com/SpecialFolders.cs`). The conclusion stands for that reason instead: a Junk
  folder the Inbox does not designate is counted as ordinary, and a decrease in it fails rather
  than being noted. Whether the Junk Email folders on the guests' stores carry that designation
  has not been read.)*
* **A move whose destination was only counted cannot be exonerated.** The census can prove an
  item was filed rather than deleted only when BOTH folders were walked item by item. An item
  moved from a small folder into one above the budget is reported as removed.

**Correction: there is no retry ladder on this machine (2026-08-24).** An earlier version of
this section predicted that a suspected loss would be re-censused twice and the run repeated
before anything failed. That is not what a `Portable` profile does. `TripwireRetryPolicy.None`
applies here, so **a suspected loss fails on the FIRST reading**, with `NO RE-CENSUS IS
CONFIGURED` rather than a ladder. The two re-censuses belong to `Production` and to the Exchange
VM's profiles; on the PST guests the first reading is the verdict. No declared profile runs the tests
again.

---

## 8. What is still open, and what was measured

**An item keeps its number for good**: code and documents point at "section 8 item N". What is open comes
first; what was measured stands under 8a, in the same run of numbers. A number that is in neither was
answered elsewhere or stopped mattering, and its text is in this file's history (before 2026-12-28).
What only a rebuilder of the machines needs is `Testbed/README.md` section 6.

17. **The generated data holds no HTML bodies, categories, follow-up flags or unsent drafts.** The
    measurement corpus is mail with a subject, a body, a read state and two dates, and stays so: its shape
    is what every published measurement rests on. The hub, bystander and identity populations add senders,
    recipients, attachments, conversations, subfolders and the other item classes (section 3b). They hold
    no unsent draft on purpose: a new unsent mail's first save lands in the Drafts of the profile's DEFAULT
    store, where no population is built. A test that needs one of the four makes it itself.
19. **Nothing counts whether a test asserted anything.** On a `Portable` profile, which is what every
    Outlook guest declares, a test that found nothing to test passes. The tests known to be exposed say so:
    `RequireProductionPopulation` and `T2/LivePopulationCoverage` print `PROVED NOTHING:` and what would
    give the test something to do, and `T1/LiveEarlyReturnGuardTests` holds them to it (Q76, Q101). The
    runner counts those lines in `summary.txt` (section 6), so a test that proves nothing and does not say
    so is what is left to find by reading. What
    still passes on a skip without that line: `LiveAttachmentKindRecallTests`' two `SKIP (the parent-open
    assertion ONLY ...)` returns, below assertions that did run, and
    `T3/OutlookHealthLiveToolShapeTests`' advice assertion, skipped where the index cannot be reached.

### 8a. What was measured

2. **Outlook accepts `@` in a store's display name**, and gives it back unchanged (2026-09-15, Office LTSC
   2024 build 16.0.17932). A profile Outlook built from a `.prf` had a data file named `tier@vm.invalid`, and
   `Store.DisplayName` read the same over COM; and `Testbed/guest/Rename-OutlookStore.ps1` renamed a root
   folder from `Outlook Data File` to `tier@vm.invalid`, which `Store.DisplayName`, the account's address
   and its delivery store followed. Typing such a name into Outlook's own Data File Properties was not
   tried, and no script does that.
6. **Microsoft Defender scans the guests as it does any PC**: read on `OutlookAI-Unindexed`, 2026-12-29, from
   its frozen checkpoint. No exclusion of any kind, by preference or by policy; real-time scanning and tamper
   protection on; signatures of 2025-09-17, because the guest has no network. So the data files, the index
   and Outlook are all scanned while a test runs. No script here changes that. The other guests come from the
   same answer file and were not read.
9. **Every profile, account and data file of a guest is made by script**; `Testbed/README.md` section 4b
   lists them. (b) `IProfAdmin` works on this Office build: the first scripts declared it with the wrong IID,
   `00020379`, where Microsoft's `MAPIGuid.h` has `0002031C` (2026-09-24). The routes in use do not need it.
10. **A one-line job's own `exit N` reaches its caller on the guests** (Q91). Until 2026-09-27
    `Testbed/guest/Register-InteractiveTask.ps1` read an inline `-Script`'s failure as 0; since then it writes
    the text as a script of its own, `work.ps1`. Every live run hands its suite over this way, at
    `-RunLevel Limited`, ending in `exit $LASTEXITCODE`: all 18 runs whose suite failed, of those whose
    records were still on the host on 2026-12-28, came back as `exit 1` with the job directory kept, on the
    indexed, the unindexed and the Exchange guests. A throw, a script that does not parse and
    `-RunLevel Highest` were tried on the host only, with the same wrapper.
21. **A machine whose index cannot be reached is not Corpus B.** Corpus B is an unindexed store on a
    working indexer: the question about its newest indexed mail is answered, with no rows. With the Windows
    Search service stopped every question to the index fails instead, with `0x80041820` within 15 ms
    (measured on the indexed guest for question 260, 2026-12). It needs no guest of its own: stopping that
    service on an indexed guest makes it.
22. **An ELEVATED Outlook does not use Windows Search at all** (Q69, 2026-09-24), and nothing announces it:
    no event, no prompt, no log line. That was why `OutlookAI-Indexed` was never indexed: until then
    `Testbed/guest/Register-InteractiveTask.ps1` registered every job at `RunLevel Highest`, so every Outlook
    it started was elevated. Measured on that guest from one checkpoint, with one profile, a graceful restart
    in between and nothing but the integrity level differing:

    | | ELEVATED (`RunLevel Highest`) | NOT elevated (`RunLevel Limited`) |
    | --- | --- | --- |
    | crawl scope | no rule in 8 minutes, Explorer up the whole time | a search root and a user INCLUDE rule for `mapi16://{SID}/` within 8 s of the start |
    | catalog | 0 Outlook rows, nothing queued | crawl running at once: 19,874 item notifications queued within 70 s |
    | `Store.IsInstantSearchEnabled` - Outlook's own view, read over COM at the same level | `False` | `True` |
    | `mssprxy.dll` - the Windows Search interfaces' proxy - loaded in OUTLOOK.EXE | no | yes |
    | per-store marker in `HKCU\...\Outlook\Search` (a DWORD named by the PST path) | never written | written |

    Microsoft's own wording for the state, as support pages quote it: *"Instant Search is not
    available when Outlook is running with administrator permissions."*

    **Ruled out, each by evidence.** The protocol handler: `Mapi16` is registered
    (`ProtocolHandlers\Mapi16\0` -> `Outlook.Search.MAPI16Handler.1` -> CLSID `{F8E61EDD-...}` ->
    Click-to-Run's `Interceptor.dll` -> `MAPIPH.DLL`), and it crawls the moment a rule exists. Outlook's
    search settings: there is no disabling value. Policy: nothing under `Windows Search` or
    `Outlook\Search`. Event logs: no protocol-handler or gatherer failure. The 25H2 key and *Default
    indexed paths* (Q68). The rule a non-elevated Outlook writes on the guest is value for value the one
    on a workstation where indexing works.

    **What the testbed does about it.** The scope is written through the documented API
    (`Set-OutlookIndexingDisabled.ps1 -Enable -Execute`, the Crawl Scope Manager interop in
    `Testbed/guest/SearchCrawlScope.cs`), and the stores are crawled with Outlook running NOT elevated
    (`Testbed/guest/Start-OutlookUnelevated.ps1`); `Testbed/README.md` section 1, 7b and 8c. The 20,000-item
    corpus was fully crawled 7.6 to 9.6 minutes after Outlook's start, four times over. **How "finished" is
    known**: the catalog's `NumberOfItemsToIndex` queues at 0, `GetCatalogStatus` back to `IDLE`, and the
    Outlook row count no longer moving; `-Verify` requires all three across two readings before it says
    `INDEXED`, and `-WaitMinutes` waits for them. **A rule alone crawls nothing**: with the scope in, the
    count stayed at zero for four minutes with Outlook closed and for six with Outlook running elevated.

    **So the live tier runs at `RunLevel Limited`** (decided 2026-09-24): the index tests need the index to
    move while they run, and Outlook and the test host need the same integrity level, because COM does not
    attach across them. `Register-InteractiveTask.ps1 -RunLevel` stays `Highest` by default,
    because the installers refuse without it. `Testbed/README.md` section 4c carries the run lines and the
    elevation audit: nothing in the live tier needs elevation.

    **The name the index files a store under is the store's own** (item 24), which a root-folder rename
    changes, and not the name in the profile's service. `outlook_health` counts an indexed store whose
    address the index does not know as a problem, so a guest's identity store is renamed BEFORE it is
    attached (section 4.1b), and is then filed as `identity@vm.invalid($be889d8b)` (section 4.2b).
23. **Outlook's Object Model Guard prompts on a guest without network** (measured 2026-09-24): Windows
    reports Defender's signatures out of date there, so Outlook treats every out-of-process COM caller as
    untrusted and raises *"A program is trying to access email address information stored in Outlook"*, a
    modal dialog on the guest's desktop that nothing answers. `Account.UserName` raised it, which is not on
    Microsoft's published list of protected members; `Account.SmtpAddress`, which is, raised it in one run
    and returned in another whose prompt was already pending; `DisplayName`, `AccountType`, `DeliveryStore`
    and its folders never did, nor did `Store.DisplayName`, `FilePath` and `IsInstantSearchEnabled`.
    Microsoft's list also covers `MailItem.Body`, `HTMLBody`, `SenderEmailAddress`, `Recipients` and
    `PropertyAccessor`, which the product reads. **Both Outlook guests therefore carry the Outlook security
    policy that approves them, written by `Testbed/guest/Set-OutlookProgrammaticAccess.ps1` (Q80)**, whose
    reading of a prepared guest is `NO-PROMPT`. A guest where the prompt is up all the same needs a person:
    `Testbed/host/Restart-Guest.ps1` refuses to quit Outlook behind any visible dialog and never answers a
    security prompt.
24. **MEASURED 2026-09-27 (Q92) - how the index identifies a store, and what a rename does to it.**
    On `OutlookAI-Indexed` from `CP-15-SIGNATURE-SUITE-STAGED` (own checkpoint `CP-15a-Q92-BEFORE`,
    restored to `CP-15` afterwards), Outlook started NOT elevated through `Start-OutlookUnelevated.ps1`,
    the index read only through `SELECT` statements, COM read only (store properties and one table
    row), the renames only through `Rename-OutlookStore.ps1`. Findings, each measured:

    - **`($Hash)` is Microsoft's documented store hash** (*Algorithm to Calculate the Store Hash
      Number*, MAPI reference; the same code is MFCMAPI's `ComputeStoreHash`): `h = h*33 + x` over the
      blob's little-endian DWORDs, then its trailing bytes. The blob is the store's `PR_ENTRYID` - which
      is `Store.StoreID`, byte for byte - for a PST, and the profile's `PR_MAPPING_SIGNATURE` for a
      cached Exchange store (`'.PUB'` mixed in for public folders). All three stores on this guest
      reproduce exactly from `Store.StoreID`: `93f42b43` (tier), `b25ac20a` (identity), `23a27f0d`
      (corpus). A PST's entry ID is fixed provider bytes plus the file's full path, so its hash
      changes when the file moves and never when the store is renamed.
    - **The name in the URL is the store's own** `PR_DISPLAY_NAME` (= its root folder's name), not
      `Store.DisplayName`, which reports the profile's name. The identity store differs (item 22).
      Two stores share a name on this guest: `Outlook Data File($b25ac20a)` (identity) and
      `Outlook Data File($23a27f0d)` (the corpus, another profile's store - the index is per Windows
      user, not per profile, and lists every profile's stores).
    - **`DIRECTORY='mapi16://{SID}/'` lists exactly one row per store root, in 2-3 ms**, including the
      two stores that hold no mail. The product's discovery sample (`TOP 2000 ... System.Kind='email'`,
      314-370 ms) saw only the corpus store, on every reading.
    - **The store UID in every item URL** (EntryID bytes 4..19) is the PST's `PR_RECORD_KEY`
      (= `PR_STORE_RECORD_KEY` = `PR_MAPPING_SIGNATURE` on a PST): `026047AA...` on all 20,012 corpus
      rows. A store with no item rows has no UID in the index at all.
    - **A rename drops the store from the index at once.** Renaming the corpus store's root folder,
      Outlook running: `Outlook Data File($23a27f0d)`'s root and folder rows were gone within 30 s and
      the catalog fell from 20,482 items to 455 within a minute, while Outlook re-pushed the store
      under `q92-corpus-renamed($23a27f0d)` - same hash - and the index held all 20,028 rows again
      13 minutes after the rename (about 2,000 items a minute). Renaming the tier store, which holds
      only folders: its 16 rows were gone within two seconds and nothing came back in 5 minutes;
      after a graceful restart and a new Outlook start, only the store-root row returned
      (`q92-renamed@vm.invalid($93f42b43)`), and the 15 folders had not returned after 8 minutes.
      `SCOPE='<that root>'` then matches 0 rows while `DIRECTORY` lists it.

    Not measured, and not measurable on a guest: the cached-Exchange half (whether the
    `PR_MAPPING_SIGNATURE` readable through `PropertyAccessor` equals the profile's, which the hash
    uses) and the delegate `/1/<name>` subtrees - both are the maintainer's workstation's shape.
    `Store.PropertyAccessor` reads raised no Object Model Guard prompt at `CP-15` (item 23).

    **Borne out by the Q87 rebuild of the same guest** (section 4.2b, `CP-10C-INDEXED`): the minted
    identity store, renamed `identity@vm.invalid`, is filed as `identity@vm.invalid($be889d8b)` - its
    own name, and a new hash because its file is a new path; the host reproduces `be889d8b` from its
    `StoreID`. `DIRECTORY` lists the three roots in 2 ms, and no two stores share a name any more.

    **Extended 2026-10-03 (Q99) - every edge case a PST can take, and what the product now does
    with it.** Same guest from `CP-15C-SIGNATURE-SUITE-STAGED` (own checkpoint `CP-15C-q99-A-base`,
    restored to `CP-15C` afterwards), Outlook NOT elevated, stores attached only through
    `guest/Add-OutlookPstStore.ps1` (which gained `-Format Ansi` for this), items created only by the
    corpus tool, the index read only through `SELECT` statements. Ten stores in all, every one filed
    under exactly `ComputeHash(Store.StoreID)`, four of them predicted on the host from the file path
    before Outlook was asked:

    - **ANSI PST** (`q99-ansi.pst`, an 84-byte 8-bit entry ID): `($54556ee0)` = the hash of its
      `StoreID`. Its `Store.DisplayName` came back ONE CHARACTER SHORT (`q99ansi@vm.invali`) while
      the root folder and the index say `q99ansi@vm.invalid` - a name lookup cannot find it at all.
      `IsInstantSearchEnabled` read False for it while its items were indexed within seconds, so that
      flag is no evidence either way.
    - **A copy at another path is another store**: `moved\q98-scratch.pst` filed as `($befbe850)`
      beside the original's `($65d10200)`, both under the name `q98scratch@vm.invalid` - two roots of
      one name that only the hash tells apart. Attached to ONE profile together, Outlook re-keyed the
      second (`PR_RECORD_KEY` `C4B808E7...` instead of the copy's `44616A9B...`); the hash, which is
      over the path, did not move. The original's root stayed listed while the store was in no open
      profile.
    - **One PST in two profiles is one root** (`identity@vm.invalid($be889d8b)` from `OutlookAI-Tier`
      and from `IdentityMint`): the hash is over the file, not the profile.
    - **The URL spelling**: the hash is lowercase hex WITHOUT leading zeros - `($ce9d6e4)` for
      `0x0CE9D6E4` (`q99-lz-12.pst`, whose path was searched for that property) - so it is compared as
      a number. A store named `q99 50% off*?x` is filed `q99 50%25 off%2A%3Fx($5159380d)`: `%`, `*`
      and `?` are percent-encoded, a space is not.
    - **A catalog reset** (`ISearchCatalogManager::Reset`, elevated, with the tier profile open): all
      three roots were listed again within 30 s and the open profile's folders re-pushed (464 items);
      the corpus store, whose profile was not open, kept only its ROOT - `SCOPE` on it matched nothing,
      because `SCOPE` matches what lies below a URL and never the URL's own row. Opening its profile
      (non-elevated) re-pushed it under the same name and hash: 8,877 rows nine minutes later, still
      climbing. A non-elevated reader can read the catalog's status, counters, crawl-scope rules and
      the roots.

    **What the product does with it** (`StoreIndexMatcher`, `MailService.TryGetStoreIndexMap`): it
    lists the roots with one `DIRECTORY` statement, computes each store's candidate hashes, and ties a
    store to the root that carries one of them and that no other store claims. A PST no root carries
    the hash of is NOT INDEXED - never searched through a same-named root of another store or profile.
    Every store whose hash input is not measured - cached Exchange (the documented input is the
    profile's `PR_MAPPING_SIGNATURE`; the product reads it from the store and from the profile section
    named by `PR_EMSMDB_SECTION_UID`, and also tries the documented entry-ID-plus-`.ost`-path variant),
    an IMAP or Outlook.com `.ost`, a store whose id would not read - is tied by its hash when one fits,
    and otherwise resolved by the name rule exactly as before, as are delegates (under the owner's
    `/1/<name>`) and every store when no map can be built. `outlook_health` says which, per store.
    (No longer: since Q113 (a) a store that is not Exchange, and since 2026-12-28 an Exchange mailbox too, is tied by its
    name and its hash together or not at all, and there is no name rule any more - `McpServer/README.md`, load-bearing
    fact 16. That goes for `StoreHasIndexRows` in item 22 as well.)

    **Q98(f), measured the same day** with the corpus tool's undated-item probe
    (`--undated-index-wait`), in a scratch Unicode PST and in the ANSI one: an appointment, a contact
    and a task saved into a PST were in the index within 3-6 s. The APPOINTMENT and the TASK carry
    `System.Message.DateReceived` - their creation time - and so sort and window like mail (the
    appointment's `System.ItemDate` is its start); the CONTACT has NO `DateReceived` (NULL), only
    `DateCreated`/`DateModified`/`ItemDate`, all its creation time. Every column the product's
    `ORDER BY` reads was present for all three except the contact's `DateReceived`. Kinds:
    `calendar|communication`, `contact|communication`, `task|communication`.

    **End to end, through the product's own server, before and after** (same day, same guest
    state). The server built from this change, and the guest's own staged server of 2026-09-27 (the
    name rule it replaces), were driven with the same read-only calls - `outlook_health`,
    `list_accounts`, `search` - over raw stdio from the console session at the Outlook's own level,
    the way `guest/Invoke-GuestMeasure.ps1` drives it. Every outcome was written down before the run.
    - **On `CorpusProfile`** (the corpus store, `q99lz@vm.invalid($ce9d6e4)` and
      `q99 50%25 off%2A%3Fx($5159380d)`): the new server tied all three by `storeHash` / `entryId` to
      exactly those segments and listed the tier profile's two stores under `storesNotInProfile`. The
      old one called the two empty stores "the local index holds nothing for", with advice to
      add them to Indexing Options, listed them `onlineOnly` in `list_accounts`, and answered a search
      scoped to either with `storeNotIndexed: true` - all three false: both stores were indexed, they
      just held no mail. Results for the corpus store, scoped or not, were identical.
    - **The decoy, on `OutlookAI-Tier`**, after a new empty PST named `Outlook Data File` was attached
      there (filed as `Outlook Data File($580470ed)`, the hash predicted from its path): a search
      scoped to `Outlook Data File` was answered by the old server with three hits from the CORPUS
      store of `CorpusProfile` - another profile's mail, under this profile's store name, as
      `freshness: "live"` - and its `outlook_health` gave that store the corpus's frontier. The new
      server searched the decoy's own root (no hits; no mail frontier, so the widest sweep window and
      `degraded: true`) and listed `Outlook Data File($23a27f0d)` under `storesNotInProfile`.
    - **Unchanged, and still open**: an UNSCOPED search is not scoped by store, so on both servers it
      returned the corpus hits too - another profile's mail, under a name this profile also uses, and
      not openable from this profile. Whether to drop or flag such hits is open (`TODO.md`); doing
      either from the map alone would also catch an Exchange store the hash did not decide.

25. **ANSWERED 2026-10-03, and its proof REMOVED the same day - where Outlook registers the Drafts
    folder it creates in a data file with no Inbox.** On the store's TRUE root folder - the parent of
    the IPM subtree, reached through the top folder's `PR_PARENT_ENTRYID` - and nowhere the object model
    hands out: not the store object, not the top folder, and there is no Inbox (bisect run E4b and run
    13, section 4.1e; F10). The non-creating lookup reads it there since `8a8911c`, which is what lets
    `discard_draft` and `update_draft` accept a draft a reply filed in such a file. The measurement came
    from the created-folder proof (`T2/LiveCreatedFolderTests`, its throwaway data file and
    `Reset-ThrowawayStore.ps1`), which ran green on that guest and was then removed with the
    requirement it proved: the maintainer dropped Q85's "may create, must report" for the draft tools
    and `discard_draft` (`Docs/overnight-review-2026-10-03.md`, D120-D125). The true-root reading keeps
    its T1 pins (`T1/ReadOnlyFolderLookupTests`); nothing on a guest re-measures it any more.
26. **MEASURED 2026-10-03 (the Q99 folder finding) - how the index spells a FOLDER name holding
    `% / \ * ?`, and what a folder-scoped search does with it.** Microsoft documents those five as
    percent-encoded "if they are in the store or folder display name" (*About MAPI URLs for
    Notification-Based Indexing*), and item 24 measured it for a store; for a folder it had never
    been measured, while the product built a folder scope from the RAW name. On `OutlookAI-Indexed`
    from `CP-17C-CORPUS-160K`, the 30-and-60 settings staged again after the restore and
    `corpus-verify --window 30 --window 60` OK, the suite staged from `eecff56`
    (`Testbed/README.md` step 8b, `TEST-READY`, 3,627 tests), Outlook started NOT elevated on
    `OutlookAI-Tier` by `Start-OutlookUnelevated.ps1`, and `T2/LiveFolderNameEncodingTests` run alone
    through `Register-InteractiveTask.ps1 -RunLevel Limited` with the opt-in: **1 passed, 1 min
    10 s**, the tripwire's post-run census 0 failures, the hub reconciled, zero tagged artifacts and
    zero test folders. Every write in the hub, through `move_mail` with `create_folder` or, for the
    one name it cannot make, `LiveOutlookTestMailer.FileTaggedItemInNewTestFolder`; the index read
    only through `SELECT` statements. Then `CP-17C` restored and the 30-and-60 settings staged again
    (`corpus-verify` OK). Raw output: `.work\q99-folders\` of the Q99 follow-up's worktree, copied with
    its `.work\q99-names\` (items 28 to 30) to the worktree `stream-245-unmerged` on 2026-12-15, when
    the follow-up was carried over; the measurements stand as recorded here once that worktree goes
    too. Findings:

    - **Outlook accepts all five in a folder name** (a PST, Office LTSC 2024): `move_mail` made
      `OutlookAI-McpTest-Folder 50% off`, `... star*`, `... why?`, `... back\slash`,
      `... 100%*? mix`, `... %2A not a star` and, inside the first, `... inner*?`; `Folders.Add`
      made `... a/b` and kept the name exactly. `list_folders` lists each under its name - the last
      as `OutlookAI-McpTest-Folder-Enc/OutlookAI-McpTest-Folder a/b`, which reads like a nested path.
    - **The URL encodes each exactly as documented**: `50%25 off`, `star%2A`, `why%3F`,
      `back%5Cslash`, `a%2Fb`, `100%25%2A%3F mix`, `%252A not a star`, and the nested one
      `.../OutlookAI-McpTest-Folder 50%25 off/OutlookAI-McpTest-Folder inner%2A%3F`. Every item was
      in the index 6 s after it was filed.
    - **The display paths do not encode**: `System.ItemFolderPathDisplay` reads
      `/tier@vm.invalid/OutlookAI-McpTest-Folder-Enc/OutlookAI-McpTest-Folder 50% off`, and
      `System.ItemPathDisplay` the same with the subject after it - names, for every one of the five.
    - **The scope the product used to build addressed nothing**: the raw-name `SCOPE`, alone or with
      its folder-path equality, matched **0** rows for every name. The encoded `SCOPE` matched the
      item, alone and with the display path spelled as names; with the display path spelled as the
      URL spells it, 0.
    - **Through the product, with the fix** (an index-only search, so the sweep could not cover for
      the index): every name found by a folder search, recursive and not, reported under its real
      folder name, `read` locating it by the URL's own folder path (`urlSegments`), and the zero-row
      guard silent; the nested item found from its parent with subfolders and not without. The `/`
      name is found by its parent's recursive search (folder
      `OutlookAI-McpTest-Folder-Enc/OutlookAI-McpTest-Folder a/b`, `urlSegments`) but cannot be
      named in `folder`, which splits on `/`: asked for that way the search finds nothing and the
      guard says the path "matched NOTHING" - a limit of the product's path syntax, not of the index.
      Since Q131 to Q136 such a folder is searched by its ID.
    - **Two oddities in the folders' OWN index rows**, which no search returns: the `back\slash`
      folder's `System.ItemNameDisplay` is `slash`, and the `a/b` folder's
      `System.ItemFolderPathDisplay` is `.../OutlookAI-McpTest-Folder a` - the index splits a display
      path on both separators. The item rows inside both folders read right.

    **What the product does with it** (`Mapi/MapiUrlSegment`, `McpServer/README.md` load-bearing
    fact 17): a folder scope spells every segment the way the index does, a delegate's
    `/1/<name>` likewise, and every URL the product reads back - a hit's folder segments, its store
    name, a display path derived from a URL - is decoded to names, one pass each way. A name holding
    none of the five builds byte for byte the scope it always did. Not measured, and not measurable
    on a guest as it stands: a STORE name in a display path (no store here has one of the five;
    decoded there by the folder evidence), a delegate's name (Exchange), and an attachment's file
    name in an `/at=` URL, which the product does not decode.
27. **MEASURED 2026-10-03 (the Q99 follow-up, D105) - a STORE name holding `% * ?` in a display
    path.** Item 26 left this half inferred: the product decodes the store part of a non-recursive
    folder search's `System.ItemFolderPathDisplay` on the folder evidence alone. The tested route to
    a store with such a name is the throwaway data file: `Testbed/host/New-LiveTestSettings.ps1`
    rendered guest one's settings from a scratch copy of `Testbed/testbed.json` that differed only in
    `throwawayStoreDisplayName` - `q99 throwaway 50% off*?x` - and the guest's `Reset-ThrowawayStore.ps1
    -Execute` (since removed with the throwaway, `078e2a3`) made the store under that name (`READY ... with no Drafts folder`). Both scripts refuse
    `/` and `\` in a store name, which Outlook does not allow, so `% * ?` is all a store name can
    carry. From `CP-17C-CORPUS-160K`, the suite staged from `9dbe8da` (master's product code, the
    measurement commit), Outlook unelevated, `T2/LiveStoreNameEncodingTests` through
    `Register-InteractiveTask.ps1 -RunLevel Limited`: **passed, 6 s**. The item was in the index
    after 6 s, under the URL store segment `q99 throwaway 50%25 off%2A%3Fx($aab47bcd)`, with
    `System.ItemFolderPathDisplay` `/q99 throwaway 50% off*?x/Deleted Items` and
    `System.ItemPathDisplay` `/q99 throwaway 50% off*?x/Deleted Items/[OutlookAI-McpTest] ...` -
    the store's NAME, never the URL spelling. A folder search of `Deleted Items` found it with
    `include_subfolders` false and true (store `q99 throwaway 50% off*?x`, folder `Deleted Items`),
    so the decode D105 put there stands. Run again from the fix's own commit in item 28's phase:
    passed, 3 s, the same spellings under a new hash (`($ce91947)` - the throwaway is a new file each
    run, so a new `PR_ENTRYID`).
    *(`T2/LiveStoreNameEncodingTests` was REMOVED 2026-10-03, with master's removal of the throwaway
    data file it wrote into (`078e2a3`, the maintainer's drop of Q85's report-it requirement). Re-pointing it
    at a store that remains - the identity store - would need new write machinery to file a probe there, and
    that store's name holds none of the five characters, so it could prove only the derivation, never the
    encoding. This measurement stands as recorded above, and `McpServer/README.md` fact 17 quotes it.)*
28. **MEASURED 2026-10-03 (the Q99 follow-up) - a folder whose name holds `/`, and every
    folder path the product prints, through `folder`.** Decided on the maintainer's behalf against
    *(Its FIX - the shared folder-path resolver of branch `q99-name-encoding-followup` - was never
    merged: since Q131-Q136 (2026-11) every tool addresses a folder by its ID, so no path is read back
    at all, and a folder whose name holds `/` is named by its ID like any other. The measurements below
    stand; the fix they led to is described as it was built, for the record.)*
    three requirements: (a) a folder path the product prints is accepted back verbatim by `folder` in
    every tool that takes one; (b) every input that resolved before resolves to the same folder; (c) a
    path that could mean two existing folders is refused, naming both. `T2/LiveFolderPathResolutionTests`
    measures (a) with two probes that cost nothing - a folder search scoped to the printed path must
    find the item, and `move_mail` to it must answer "already in the target folder", which only the
    folder it is in can make it say - and (c) on a parent holding both `x/y` and `x` > `y`.
    **Before, on master's product code** (`9dbe8da`, same guest, same route as item 27; both tests
    failed, as expected):
    - **Printed forms.** `list_folders` and an index hit printed `Parent/a/b` (names joined by `/`);
      an exhaustive hit printed only the leaf (`OutlookAI-McpTest-Folder deep`); `read` printed
      Outlook's `\\tier@vm.invalid\Parent\...`; `move_mail`'s `toFolder` printed
      `Parent/OutlookAI-McpTest-Folder back%5Cslash`. Of those, only the `list_folders` and index forms
      came back, and only for names without `/`.
    - **Outlook's own `Folder.FolderPath`** (phase 1b, `bf161ec`, read off `move_mail`'s `toFolder` and
      the folder helper) escapes three characters inside a name and leaves two: `50% off` ->
      `50%25 off`, `back\slash` -> `back%5Cslash`, `a/b` -> `a%2Fb`, `100%*? mix` -> `100%25*? mix`,
      `%2A not a star` -> `%252A not a star`, `star*` and `why?` unchanged. `%` itself is escaped, so a
      decode of those three is exact.
    - **`Folders[name]` finds a name holding `/`**: `True` for `OutlookAI-McpTest-Folder a/OutlookAI-McpTest-Folder b`.
      `goto_folder` reached the `back\slash` folder and refused the `/` one ("was not found").
    - **No refusal on the ambiguous path**: search answered 0 hits with the zero-row guard, `goto_folder`
      opened a folder, and `move_mail` MOVED the item into `x` > `y` - the old split's guess.

    **What the product does now** (`Services/FolderPathResolver`, `McpServer/README.md` load-bearing
    fact 18): one printed form everywhere - store-relative names joined by `/`, `read`'s `folder`,
    every hit and `move_mail`'s `fromFolder`/`toFolder` included - and one reader that matches a path
    against each level's real child names through `Folders[name]`, refusing a path that has two
    readings and, for `create_folder`, a missing rest that could go in two places. *(Revised the same
    day by the review of this fix - item 30: names with a `/` or a space at an end, the plain split's
    own place to build, absence only on `MAPI_E_NOT_FOUND`, and one resolution per store per batch.)*

    **After, from the fix's own commit** (`a3abbec`; the same route, from `CP-17C-CORPUS-160K` with the
    settings rendered for the throwaway name of item 27 and `Reset-ThrowawayStore.ps1 -Execute`; the
    suite `TEST-READY`; `LiveFolderPathResolutionTests`, `LiveFolderNameEncodingTests`,
    `LiveAttachmentNameEncodingTests` and `LiveStoreNameEncodingTests` in one run): **5 passed, 0
    failed, 2.8 min**, the tripwire's post-run census 0 failures, the hub reconciled, zero tagged
    artifacts and zero test folders.
    - **Every printed path came back.** For the four cases - a plain parent, a plain nested folder,
      `back\slash`, and `OutlookAI-McpTest-Folder a/OutlookAI-McpTest-Folder b` - `list_folders`, the
      index hit, the exhaustive hit, `read` and `move_mail`'s `toFolder` all printed the same path
      (`OutlookAI-McpTest-Folder-Res/OutlookAI-McpTest-Folder back\slash`, `.../OutlookAI-McpTest-Folder
      a/OutlookAI-McpTest-Folder b`), and for every one of them a folder search scoped to it found the
      item and `move_mail` to it answered "The item is already in the target folder". `goto_folder`
      opened both special folders. In `LiveFolderNameEncodingTests` the `a/b` folder was found by its
      own printed path as well as through its parent.
    - **The ambiguous path was refused by all three tools, naming both**: "The folder path
      '...-Amb/...x/...y' names 2 different folders, because a folder name may itself contain '/':
      '...-Amb' > '...x' > '...y', and '...-Amb' > '...x/...y'. It was refused rather than guessed, and
      nothing was done." - an `ArgumentException` from search and `goto_folder`, the item's error from
      `move_mail`, which left the item where it was.
    - **`move_mail`'s `toFolder` now reads `50% off`, `100%*? mix`, `%2A not a star`, `back\slash`**,
      the names, where phase 1b read `50%25 off`, `100%25*? mix`, `%252A not a star`, `back%5Cslash`.
    - **Two lines in the record are not findings**: the ambiguity test's "before the nested twin" and
      "parent/x alone" index-only searches answer 0 hits with the zero-row guard, because they run
      seconds after the items were filed and the index had not caught up; neither is asserted. What
      they show is that both paths resolved without a refusal.
    - Raw output: `.work\q99-names\` of the same worktree (`phase-p2.log`, `p2-results\`). Then `CP-17C`
      restored and started, the 30-and-60 settings staged (`D45B777E...`, 1,902 bytes, windows 30 and
      60), `corpus-verify --window 30 --window 60` OK, the guest saved and the lease released.
29. **MEASURED 2026-10-03 (the Q99 follow-up) - an ATTACHMENT's file name in an `/at=` URL.**
    Microsoft says the five characters are encoded "if they appear in the message or attachment".
    `T2/LiveAttachmentNameEncodingTests` on guest one (phase 1b, the suite from `bf161ec`, master's
    product code, from `CP-17C-CORPUS-160K` with the 30-and-60 settings, Outlook unelevated, through
    `Register-InteractiveTask.ps1 -RunLevel Limited`), one tagged draft in the hub carrying the probes:
    - **Writing `PR_ATTACH_LONG_FILENAME` is refused** by Outlook's `PropertyAccessor`:
      `UnauthorizedAccessException: The property "http://schemas.microsoft.com/mapi/proptag/0x3707001F"
      does not support this operation` (phase 1). So a name reaches an attachment only through its
      FILE (which can hold `%` and none of `/ \ * ?`), a display name (anything), or an embedded item.
    - **The URL carries the file name, NOT encoded**: `OutlookAI 50% off.txt` and
      `OutlookAI %2A look-alike.txt` appear in `/at=<id>:<name>` exactly as they are - unlike a store or
      folder name, whose `%` is `%25`. The row's `System.Subject` is `<file name> (<parent subject>)`
      and `System.ItemPathDisplay` `/tier@vm.invalid/Drafts/<parent subject> : <file name>`.
    - **A display name never reaches the URL**: five probes shown as `OutlookAI star*.txt`,
      `... why?.txt`, `... back\slash.txt`, `... a/b.txt` and `... 25% shown.txt` were filed under their
      file names, `att3.txt` to `att7.txt`.
    - **An embedded item's file name is its subject minus `[ ] / \ * ?`**, with `.msg`:
      `OutlookAI-McpTest d39404740426c2848 emb 50% ab backslash star why zqand39404740426c2848.msg`,
      display name the full subject - and it had no attachment row after 300 s.
    - **Through the product**: for all eight indexed probes the hit's `attachmentFileName` was the real
      file name, `read` opened the parent by the URL's own folder path (`urlSegments`), its attachment
      list held that exact name at the probe's index, and `save_attachment` saved it at its true size
      (75, 88, 68, 77, 86, 82, 78 and 80 bytes).

    **So the product decodes nothing in an attachment's file name**, and must not: a decode would turn
    `%2A look-alike.txt` into `* look-alike.txt`. `/ \ * ?` in an attachment's file name stay
    unmeasured - only mail from another system can carry them. Since 2026-12-28 everything after the
    attachment's own code counts as its name, so a hit on a name with a `/` is that attachment
    (T1 `AttachmentNameEncodingTests`). The test now pins the unencoded spelling, the agent's chain for every name the index can carry, and that Outlook still
    strips the four from an embedded item's file name; it waits only for the rows the index makes.
    From the fix's own commit (item 28's run) it passed in 21 s: all four rows in 10 s, the same
    spellings, the chain whole (saved 75, 88, 68 and 79 bytes), and the embedded item's file name
    again without `[ ] / \ * ?`.
    *(The test stayed on the unmerged branch until 2026-12-15, when stream 245 carried it to master
    (the maintainer's Q245): it takes the hub's `store_id` there and saves into a folder of the run's
    own inside OutlookAI's download folder (Q198 (a)), and T1 `AttachmentNameEncodingTests` pins the
    parser's half - the `/at=` file name taken as written while the folder segments of the same URL
    are decoded. Its first run on master's code, on `OutlookAI-Indexed3` from `CP-24C-FROZEN-CLOCK`
    (run `20261215-143139-indexed-a4064b68a528`, commit `a4064b6`), passed in 34 s: all four rows in
    10 s, the same spellings, `read` locating the parent by `urlSegments`, the four saved at 87, 100,
    80 and 91 bytes, and the embedded item's file name again without `[ ] / \ * ?`.)*
30. **MEASURED 2026-10-03 (the review of item 28's fix) - folder names with a `/` or a space
    at either end, or holding `//`, and what `Folders[name]` answers for a name that is not there.**
    *(Of the fixes below, the TRAILING-SPACE half is merged with Q131-Q136 (2026-11): `WsSqlBuilder` and
    `MapiItemUrl.TryBuildFolderPathDisplay` keep a name's trailing space, and `FolderScopeResolver` scopes
    such a folder by its separator, or by its parent and display path. The rest belonged to the
    path resolver, which was not merged - see item 28.)*
    An independent review found item 28's fix not merge-ready: four ways `move_mail` could land
    somewhere other than meant. Its decisions, all taken on the maintainer's behalf against item 28's
    requirements (a)-(c), are in `McpServer/README.md` load-bearing fact 18; this item is the
    measurement one of them asked for first ("measure on guest one whether Outlook accepts these
    names; whatever is accepted gets fixed").
    **Measured, on the reviewed product code** (`4e29a1d`, which adds only the measurement to the test;
    guest one from `CP-17C-CORPUS-160K` with the 30-and-60 settings, Outlook unelevated, through
    `Register-InteractiveTask.ps1 -RunLevel Limited`; `T2/LiveFolderPathResolutionTests.FolderNamesWithEdgeSlashesOrSpaces_*`,
    each folder made by the test helper under `OutlookAI-McpTest-Folder-Edge` with one tagged item):
    - **Outlook keeps all five names exactly as asked**: `/OutlookAI-McpTest-Folder lead`,
      `OutlookAI-McpTest-Folder trail/`, `OutlookAI-McpTest-Folder a//b`,
      ` OutlookAI-McpTest-Folder lead space` and `OutlookAI-McpTest-Folder trail space `. None is
      refused, so there is no refusal to pin and every one had to be fixed.
    - **`Folder.FolderPath` escapes each `/` as `%2F` and keeps the spaces** (`...-Edge\%2FOutlookAI-McpTest-Folder lead`,
      `...\OutlookAI-McpTest-Folder trail%2F`, `...\OutlookAI-McpTest-Folder a%2F%2Fb`); the index URL
      spells the names the same way (`/0/OutlookAI-McpTest-Folder-Edge/%2FOutlookAI-McpTest-Folder lead/...`,
      `.../OutlookAI-McpTest-Folder trail space /...`) and `System.ItemFolderPathDisplay` holds the names
      (`/tier@vm.invalid/OutlookAI-McpTest-Folder-Edge//OutlookAI-McpTest-Folder lead`). All five rows
      were in the index within 6 s.
    - **`Folders[name]` finds every one of them by its exact name** (`True` five times), trailing space
      included.
    - **`Folders[name]` for a name that is not there raises `COMException 0x8004010F`** ("The attempted
      operation failed. An object could not be found.") - `MAPI_E_NOT_FOUND`, five times out of five.
      This is the one answer the product now reads as "no such folder"; any other failure aborts the
      lookup (review finding 4, `OutlookComSession.IsFolderNotFound`).
    - **Before the fix, 16 of the 20 round trips failed.** `list_folders`, the index hit, the exhaustive
      hit and `read` all printed the right path for every name - `...-Edge//OutlookAI-McpTest-Folder lead`,
      `...-Edge/OutlookAI-McpTest-Folder trail/`, `...-Edge/OutlookAI-McpTest-Folder a//b`,
      `...-Edge/OutlookAI-McpTest-Folder trail space ` - and none of those four came back: a folder
      search found nothing, and `move_mail` to it answered "Target folder '...-Edge/OutlookAI-McpTest-Folder lead'
      does not exist" (the old split dropped the empty part and the trailing space). Only
      ` OutlookAI-McpTest-Folder lead space` came back, because only the path's OUTER spaces were ever
      trimmed and that space sits inside it.
    Raw output: `.work\q99-names\phase-p3a-2.log` of the same worktree. Then `CP-17C` restored and started,
    the 30-and-60 settings staged (`8F821EE7...`, 1,902 bytes), `corpus-verify` OK, the guest saved and
    the lease released.

    **What the product does now** (fact 18): the raw split - empty parts and edge spaces kept - is read
    beside the plain split, so each of the five names is found by the path the product prints for it;
    a path whose two spellings name two folders (`Parent/x/` beside `Parent/x` and `Parent/x/`) is
    refused naming both. One name stays out of reach on purpose: a name made only of `/` and spaces
    prints a path that also reads, the old way, as its parent - always ambiguous, refused (not measured
    whether Outlook accepts such a name).

    **After - run 1, from `4ef644a`** (guest one, the same route; 18 tests: the four classes of items
    27 to 30 plus `LiveMoveArchiveTests`, `LiveFolderScopeTests` and `LiveSweepScopeTests`, because the
    review's fix changes how `move_mail` and every folder search read a path; settings rendered for
    item 27's throwaway name): 9 passed, 9 failed, 11.2 min.
    - **The new probes of a `/`-named folder all held** (`ASlashNamedFolder_*`): the freshness sweep,
      not index-only, swept it (`folder_only`, 1 swept, 0 skipped, listed as
      `tier@vm.invalid/...-Via/...a/...b`); a folder-scoped exhaustive scan scanned 1 folder and found
      the item; `show_search_results` left the window on it; `move_mail` out of it and back by the
      `fromFolder` it printed landed in it again; `move_mail` into its existing subfolder landed there;
      and a new subfolder through it was refused with and without `create_folder`, outcome `unchanged`,
      naming both places, with no folder left behind. The ambiguous path was again refused by search,
      `move_mail` and `goto_folder`, naming both.
    - **Edge names: 4 of 5 came back from every printed path, and `Parent/x/` beside `Parent/x` was
      refused naming both while `Parent/x` stayed its own.** The fifth, the TRAILING-SPACE name, came
      back through `move_mail` ("already in the target folder") and through no folder search: the index
      holds `...-Edge/OutlookAI-McpTest-Folder trail space ` with the space (URL and
      `System.ItemFolderPathDisplay` both), and the folder's display path, the equality and the SCOPE
      were each TRIMMED on their way into the statement. Fixed in `2119dd1` (nothing is trimmed at the
      end any more; T1 pins it).
    - **Five tests failed only at the hub reconciliation that ends them** ("1 item(s) carrying run
      marker ... remain in: Archive [OUTSIDE WRITE ALLOWLIST]") - every one AFTER its own assertions had
      passed - because `LiveMoveArchiveTests.MoveChain_TestFolderRoundTrip_Archive_Guards_Audit_Cleanup`,
      in the same collection, had failed first and left its item in the hub's Archive folder: "hub
      archive resolution failed after archiving: NoDesignatedArchiveFolder" - `archive_mail` created and
      used the PST hub's Archive folder, and the read-only archive lookup then did not find it
      designated. Every `move_mail` step before that passed (into a created folder, undo by `fromFolder`,
      cross-store refusal, Deleted Items refusal); no archive code changes on this branch.
    - **Two more failures with nothing to do with folder paths**: `LiveSweepScopeTests.ControlledCorpus_*`
      (its self-sent seed did not arrive through the mail sink within 240 s) and
      `LiveFolderScopeTests.ApostropheInAFolderName_*` (a single-name folder, so no resolver; the index's
      zero-row advice fires for a folder created seconds earlier - the test expects silence, which
      predates gap G5 making the guard judge the index rows alone).

    **After - run 2, from `2119dd1`** (15 tests: the same, without those three): 14 passed, the
    trailing-space name still found by no folder search, everything else - the reconciliation included -
    passed, 4.5 min. With nothing trimmed, the SCOPE ending with the space still matched no row.

    **Measured in run 3, from `04dd4b6`** (the review's fix merged with master at `27161ae`; the edge test
    now asks the index, SELECT only, what each statement shape answers, from the item's own URL): for
    the folder `OutlookAI-McpTest-Folder trail space ` - SCOPE its URL: **0 rows**; its URL with the
    separator (`.../trail space /`): 1; trimmed: 0; the space as `%20`: 0; the PARENT's URL with
    `System.ItemFolderPathDisplay` equal to the folder's display path (space kept): 1; its URL with the
    separator plus that equality: 1. For `OutlookAI-McpTest-Folder a//b`, the control, every shape: 1.
    **So the index does not match a SCOPE that ends with a space**, and the product now scopes a folder
    whose name ends with whitespace by its URL with the separator (with `include_subfolders`) or by its
    parent narrowed by its exact display path (without) - every other folder exactly as before
    (`FolderScopeResolver.ForPrimaryStoreSegments`, T1 pins both). Run 3 - `LiveFolderPathResolutionTests`
    (4), `LiveFolderNameEncodingTests` and `LiveFolderScopeTests` without the apostrophe test: **9 passed,
    0 failed**, 4.1 min, every printed path of all five edge names came back, the hub reconciled, zero
    tagged artifacts and zero test folders. Then `CP-17C` restored and started, the 30-and-60 settings
    staged (`102620F3...`, 1,902 bytes), `corpus-verify` OK, the guest saved and the lease released.
    Raw output: `.work\q99-names\phase-p4.log`, `phase-p5.log`, `phase-p6.log` of the same worktree.

    **Re-review, the same evening (N3, N4).** A deep path no longer fails when one child of a folder on it
    cannot be read: that child is skipped, as `list_folders`' walk skips it, and the joined names are then
    looked up directly at that folder; the walk's budget is checked per child. A trailing-space folder
    inside a trailing-space folder is scoped by the parent's URL WITH its separator - the measured shape
    above (`SCOPE=folder/`). Both are pinned in T1. The live tier gained a five-part path (`plain deep`)
    and that nested case (`nested trailing space`), committed and NOT yet run: guest one was leased by
    another agent when they were ready, and the branch was then parked by Q114 (folder addressing by ID).

    **Carried over onto folder IDs, 2026-12-15 (stream 245, the maintainer's Q245).** N3 belonged to the
    path resolver and went with it: no folder is reached by a path any more. N4's scope was already
    master's (`FolderScopeResolver.BuildPrimary`, T1 since `4f3b3ed6`), and T1 `FolderIdToolTests` now
    pins it through a folder's own index row too, with `%2F` at a name's ends. The five names and the
    nested case run as two tests of `T2/LiveFolderNameEncodingTests` that address each folder by its
    ID - the index half needs the index, the Outlook half runs on both kinds of guest. The folders are
    made by `create_folder`, the two names that do not start with the test-folder prefix by
    `LiveOutlookTestMailer.FileTaggedItemInNewTestFolder`. **Measured on `OutlookAI-Indexed3`** (from
    `CP-24C-FROZEN-CLOCK`, run `20261215-143139-indexed-a4064b68a528`, commit `a4064b6`; both tests
    passed with the rest of the folder classes, 22 of 22, the hub reconciled):
    - Outlook kept all six names, and `create_folder` kept `trail/`, `a//b` and both trailing spaces
      exactly as asked.
    - Every item was in the index 6 s after it was filed, spelled as before (`%2FOutlookAI-McpTest-Folder
      lead`, `trail%2F`, `a%2F%2Fb`, every space kept), its `System.ItemFolderPathDisplay` the names.
    - Each folder was found by its ID with and without subfolders, through its own index row
      (`scope.folderFoundVia: index`), the hit's folder its names joined by `/` and `read` locating
      it by `urlSegments` - the nested trailing-space folder too, whose parent's scope keeps its
      separator.
    - The folders' own rows keep the names in their URLs, trailing spaces included, while their own
      `System.ItemFolderPathDisplay` is cut at a `/` in a name or dropped to the parent
      (`.../OutlookAI-McpTest-Folder trail` for `trail/`, `.../OutlookAI-McpTest-Folder a/` for
      `a//b`) - item 26's oddity again, in rows no search returns. A `DIRECTORY` listing of the
      trailing-space folder `outer ` answered 0 rows, as a `SCOPE` ending with a space does.
    - `list_folders`, `read`, a full scan's hit and a move out to the parent and back by the
      `fromFolderId` it printed all gave each folder as its names joined by `/`, with its ID.
      `find_folder` offered each for its own name: `exact` for the three `/` names, `partial` for the
      three with an edge space, because it trims the name it is given.
    **On `OutlookAI-Unindexed`** (from `CP-18B-FROZEN-CLOCK`, run `20261215-145133-unindexed-a4064b68a528`,
    commit `a4064b6`; the Outlook half passed with the rest of the folder classes that guest runs, 12 of
    12, the hub reconciled): the same six names kept and every print the same. With no index there, the
    check of recent mail found each item itself, and its hit (`source: live`) gave the folder as its
    names joined by `/`, with its ID - where such a hit gave only the folder's own name until the same
    carry-over.
    Raw output: `.work\guest-live-runs\` of the worktree `stream-245-unmerged`.

    **The two bugs those runs found, fixed the same day (stream 245b).** `find_folder` trimmed the name
    it was given, hence the three `partial` matches above; it matches the name as given now. And
    `create_folder` read an unreadable list of the parent's folders as "no folder of this name", so a
    failed `Folders.Add` could report a folder that was there all along as made; such a list refuses
    the call now, before anything is made (T1 `FolderIdToolTests`; an unreadable list cannot be made on
    a guest). The Outlook half gained both checks. On `OutlookAI-Indexed3` (from `CP-24C-FROZEN-CLOCK`,
    run `20261215-165423-indexed-7913217da100`, commit `7913217`) `find_folder` offered all six folders
    as `exact`, and `create_folder` asked again for the four names it makes refused each, naming that
    folder's ID. The same run found no case through a full scan: on a store with Instant Search the
    scan matches terms through Outlook's own index (`ci_phrasematch`), which takes a just-filed item only
    once it has indexed it, and under that day's load it had not - the check of recent mail found every
    item itself (`source: live`) on that indexed guest. The test now asks the full scan again for up to
    three minutes, and records the engine and the wait. Raw output: `.work\guest-live-runs\` of the
    worktree `stream-245b-folder-bugs`.
31. **MEASURED 2026-10-03 (Q114/Q115) - what a FOLDER's id is, what it survives, and what the index
    keeps of it.** The maintainer decided
    that tools address a folder only by a unique id, its name kept for display (Q114), and asked
    whether a folder-scoped search can be answered correctly from the index alone while Outlook is
    down (Q115). Measured on both guests, Office LTSC 2024 (16.0.17932), every Outlook start NOT
    elevated: `T2/LiveFolderIdentityTests` through `Invoke-LiveTierOnGuest.ps1` with
    `-FilterSuffix '&FullyQualifiedName~LiveFolderIdentityTests' -SkipHubReset` - on
    `OutlookAI-Unindexed` from and back to `CP-13B-LIVE-GREEN` (1 of 1, at `189a965`), on
    `OutlookAI-Indexed` 3 of 3 at `189a965` from and back to `CP-17C-CORPUS-160K`, and 3 of 3 again at
    `d9d5ed8` and `7418ea4` from and back to `CP-18C-ALL-KINDS`, its resting checkpoint by then, the
    settings staged each time; and a read-only COM probe of every store's ids on `OutlookAI-Unindexed` around two
    graceful restarts (`Restart-Guest.ps1`) and a byte copy of a scratch PST attached with
    `Add-OutlookPstStore.ps1`, the guest restored to `CP-13B` afterwards (raw output: `.work\q114\` of
    that worktree). Every write in the hub, through `move_mail` with `create_folder` and three new
    tested helpers (`LiveOutlookTestMailer.RenameTestFolder`, `MoveTestFolder`, `SoftDeleteTestFolder`,
    which refuse anything that is not a test folder); the index read only through `SELECT`. Findings:

    - **A PST folder's id** is `Folder.EntryID` = its `PR_ENTRYID`, 24 bytes: four zero flag bytes (a
      long-term id), the store's `PR_RECORD_KEY` (16) and the folder's node id (4, little-endian,
      type 0x02) - [MS-PST] 2.4.3.2. It survived a rename, a move within the store, a soft delete
      (`Folder.Delete`, into Deleted Items - the old id then opens the folder THERE) and two graceful
      restarts (all 37 ids of 4 stores, their `StoreID`s and record keys identical); an item inside
      kept its own id through its folder's rename and move. A folder deleted and made again under the
      same name and parent got a new id ([MS-PST] 2.2.2.6: node ids come from a per-type counter).
      `GetFolderFromID` opened every id WITHOUT a store id - nine stores on the two guests, the default
      among them - and from lower-case hex. The note in `LiveOutlookTestMailer.RemoveEmptyTestFolder`
      that a soft delete gives a NEW EntryID was wrong for a PST, and is corrected.
    - **A node id is not unique across stores.** Every PST gives its default folders the same node
      ids - root 0x8022, Deleted Items 0x8062, Inbox 0x8082, Outbox 0x80A2, Sent Items 0x80C2 - so only
      the store UID tells two PSTs' Inboxes apart, and one hex digit separates two sibling folders'
      ids (Inbox `...82800000`, Outbox `...A2800000`).
    - **The other candidates fall away.** A PST folder's `PR_RECORD_KEY` is its 4-byte node id
      (store-scoped, as MAPI documents for folders); `PR_SOURCE_KEY`, `PR_PARENT_SOURCE_KEY` and
      `PR_LONGTERM_ENTRYID_FROM_TABLE` are absent on a PST folder object (`0x8004010F`); `StoreID` is
      the store's `PR_ENTRYID`, 114 to 172 bytes for these Unicode PSTs because it holds the file path.
    - **A byte copy of a PST**, attached to the profile while its original was open, was RE-KEYED by
      Outlook: a new record key, so every folder id of the copy differs from the original's in the UID
      part while the node ids stay equal; the original kept its key, and both keys survived a further
      restart.
    - **The index keeps no folder's whole id, but every row's own node id.** `System.ProviderItemID`
      is `N` and the row's node id in ten decimal digits on every folder and item row compared
      (`Inbox` `N0000032898` = 0x8082; an item row its own message node id, never its folder's) - the
      "provider item ID" a store pushes with each MAPI URL (*About MAPI URLs for Notification-Based
      Indexing*: "send only the provider item ID for folders"). A folder's own row (`System.ItemType`
      `MAPI/Folder`) has the names path as its URL and no id segment, as documented; an item row names
      its folder only by that path. Every one of the 1,688 property descriptions the property system
      names was asked of each row (any the index refused as a column was dropped): none holds the
      24-byte folder id in hex, base64 or the URL encoding.
    - **So a PST folder id finds its index scope with no Outlook call**: the one root whose item URLs
      carry the id's store UID, then the one row under it whose `System.ProviderItemID` is the id's
      node id. Seven folder ids of the three indexed PSTs - six of up to 172 items and Corpus A's
      largest, 88,037 items in a 160,000-item store - mapped exactly to the URL built from their names,
      in 59 to 114 ms each (422 ms for the first, cold). A one-item folder's item row moved to the new
      path 6 s after a rename and 10 s after a move (first run); in the second run the item row and the
      folder's own row - found at its new URL by the same `System.ProviderItemID` - moved together, in
      10 s and 8 s. Each row moved at once: never at both paths, never at neither, at a 2 s poll.

    Not measured, and not measurable on these guests: Exchange - 46-byte ids ([MS-OXCDATA] 2.2.4.1:
    the mailbox GUID and the folder's FID), whose `System.ProviderItemID` in an OST's rows is unknown
    and, if it is an OST node id, is not held in that id; IMAP and Outlook.com stores; a move to
    another store (documented: a new id); export and import; a mailbox seen through two stores. The
    test is written to run as it stands on the Exchange guest.

---

## 9. Known limits, honestly

* **`testHubStoreDisplayName` doubles as an SMTP address**, which is why the hub PST has to be
  named after the dummy account. It is a constraint the tests impose on the machine, not a
  design anybody chose.
* **Several tests assume a tiny hub** and would break their paging assertions
  against a 20,000-item one (`Phase7LiveMcpToolShapeTests` asserts the hub holds between 2 and
  99 items; `LiveMailServiceTests.ListFolders...` asserts the hub tree fits one page). They
  carry `Requires=SmallHubStore`. This is the reason the two machines cannot share one settings
  shape.
* **The two Outlook guests prove neither the delegate-store nor the cached-Exchange paths**:
  `Requires=DelegateStore` needs a mailbox somebody else owns, and `Requires=CachedExchange` an Exchange
  server. The Exchange VM runs the second (section 4.4), and since 2026-12-28 the first too, in a second
  Outlook profile where the test account's mailbox is somebody else's (section 4.21).
* **Roaming signatures in classic Outlook on Microsoft 365 Apps are not tested, and cannot be here
  (Q153, decided by the maintainer 2026-11-17: no Microsoft 365 Apps in the testbed).** OutlookAI's
  handling of them - an account's copies (`Name (address)`) read-only and its defaults left to
  Outlook where its signatures may roam - is proven in T1 only (`T1/SignatureEnvironmentTests`,
  `SignatureManagerTests`, `SignatureSelectionTests`), against fakes of the registry and the folder.
  Office LTSC 2024, which every test machine runs, showed no roaming on the Exchange test VM while the
  testbed's four connected-experience policy values were set (stream A's R1 and R3, 2026-11-17); with
  them removed it had a signature made in Outlook on the web within about three minutes, as a
  `Name (address)` copy, and made it the account's default for new mail (stream E2's R3 run 2,
  2026-11-18, decision 194 (b)). So the policy, not the Office version, kept roaming away, and the
  copies told it both ways.
  G2 is settled since 2026-11-18: with the setting made before Outlook starts, by the runner's
  `-SignatureSettings` step (section 4.14), an account's own default ranks above a Group Policy's and a
  deployed one. Cloud Policy was not measured: it is the same value in a key of its own, and OutlookAI
  treats it as it treats Group Policy.
* **The guests' SDK is pinned to the one release `Testbed/MEDIA.md` names**, 11.0.100, and nothing holds it
  equal to the workstation's - no `global.json` exists. A guest result that differs from the workstation's
  for no reason in the code can come from there.

* **The VM bucket runs green on both guests** since 2026-10-03: the unindexed filter on
  `OutlookAI-Unindexed` (section 4.1e, `CP-13B-LIVE-GREEN`), and with the index tier on `OutlookAI-Indexed`
  (section 4.2f, `CP-19C-LIVE-GREEN`). Two things in it were decided on the maintainer's behalf
  (`QUESTIONS.md`): a renamed derived draft's ConversationId is held to Exchange's promise on Exchange and
  to the kept topic's hash elsewhere (F8), and on Office LTSC 2024 the user's close of the last window may
  end an Outlook OutlookAI started (F9).

* **The VM runs a different Office from the maintainer's machine, by 3,598 builds, and that is
  accepted rather than fixed.** Measured 2026-09-15: the guest is `ProPlus2024Volume` on
  `PerpetualVL2024`, build 16.0.**17932**.20884; the maintainer's machine is
  `ProPlusSPLA2021Volume` on `Production::LTSC2021`, build 16.0.**14334**.20848. **DECIDED
  2026-09-15: stay on Office 2024.**

  This is a **deliberate exception to the principle the testbed is otherwise built on**. That
  principle - stated in `Testbed/MEDIA.md` - is that the guests match the maintainer's
  configuration on purpose, because that configuration is where the userbase sits; it is what
  justified carrying the maintainer's locale over verbatim rather than building a tidy en-US box.
  The Office version does not follow it, and saying so is better than leaving the inconsistency
  for a reader to find and mistake for an oversight.

  **The consequence is the one section 2.1 already names: an Outlook build difference is the
  first thing to suspect when a live test behaves differently on the VM than on the maintainer's
  machine.** With 3,598 builds between them that suspicion is well founded, and this entry is why
  section 2.1 says it. Anything that reproduces on the VM and not on the host, or the reverse, is
  a build-difference candidate until ruled out.

  **DECIDED 2026-09-24, and it settles the version policy for good (Q73).** The maintainer's
  words: *never* a subscription - no Microsoft 365 Apps, on any machine. So:

  * **The guests stay on Office LTSC 2024**, the perpetual volume-licensed release.
  * **The maintainer's workstation stays on Office LTSC 2021 until he chooses to move it**, and
    until then it counts as **a production user on an older version**: a defect that reproduces
    only there is a real defect a real user on that version would hit, reported by the one user
    who happens to be the maintainer. LTSC 2021 left Microsoft support on 13 October 2026; that
    is his call, not the testbed's.
  * **There is no current-channel coverage anywhere, and that is accepted.** Most users on
    Microsoft 365 run builds newer than either machine. Nothing in this repository can close that
    gap without a subscription, and the subscription is ruled out.
  * **No later Office is expected, and nothing here is built for one** (Q223, 2026-12-28; `AGENTS.md`).
  * **What LTSC 2021 does differently can be measured since 2026-12-28**: `CP-18B-OFFICE2021` on
    `OutlookAI-Unindexed3` is that guest with LTSC 2021 in place of 2024 (section 4.20). No runner restores
    it by itself.

* **Neither the corpus nor Office's 30-day grace ages on the two Outlook guests**, because their clocks are
  frozen inside both (Q130; `Testbed/MEDIA.md`, "The licence clocks"). Off a frozen clock both matter. A
  corpus of three weeks old was 27 days stale, its 1-day and 7-day windows selecting nothing;
  `corpus-verify` refuses one, and is asked before a measurement. An Office past its grace still starts over
  COM and reads, and creates no item any more, which is what the Exchange VM meets every month. A user
  meets neither clock: the maintainer's own Office is activated for good.
