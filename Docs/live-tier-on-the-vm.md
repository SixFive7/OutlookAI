# The live-test machines: why they are as they are, how to run them, and how to read a run

**Who this is for.** Somebody who runs the live tests, builds or repairs a test machine, or reads a run that failed. The
steps to build each machine are in `Testbed/README.md`, and so is how a run is started (sections 4c to 4e there); the
install files are in `Testbed/MEDIA.md`; names, checkpoints and ids are in `Testbed/testbed.json`. This document says what
stands behind them: why each part is as it is, which traps there are and how to recognise them, and the measured facts that
steps, limits and code rest on. Where nothing else is said, a fact was measured on Office LTSC 2024, 16.0.17932.

**Read the Mailbox Safety section of `AGENTS.md` first.** Every rule in it holds on a test machine too, and the guards of
section 6 are what enforces it.

**Secrets are not in this repository, which is public.** Where a step needs one, this document says which, never the value.

---

## 1. What the Outlook guests are, and why

### 1.1 Two guests, because one Outlook profile cannot split the index

Part of the live tests needs mailboxes that Windows Search holds, and another part needs mailboxes it does not hold. Windows
Search takes Outlook in by one address for each Windows account, `mapi16://{SID}/`, and that covers the account's whole
Outlook profile. Indexing Options has one switch for it. A rule for a single store exists
(`mapi16://{SID}/<name>($<hash>)/`, through `ISearchCrawlScopeManager::AddUserScopeRule`), but the dialog can neither set
nor show one: every excluded `mapi` address has the same name there, "Microsoft Outlook".

So the split is per machine: on `OutlookAI-Indexed` every store is in the index, on `OutlookAI-Unindexed` none is. Each has
one Windows account, `vmadmin`, which its answer file makes. Section 2.4 has how the state is set, proven and lost.

### 1.1a The index state belongs to the machine, not to an account

Two Windows accounts on one machine, one in the index and one not, would rest on Windows Search keeping one account's scope
out while it takes another's in. Nobody has measured that. Measure it before the two guests are ever folded into one
machine.

### 1.2 Two Outlook profiles on each guest, because the corpus tool refuses an account

`corpus-build` refuses a profile that holds a mail account, and no switch overrides it. It makes unsent items by the
thousand, and a flag that did not take has put thousands of them in an Outbox: with an account they would have been sent.

So the test data is built in the **corpus profile**, `CorpusProfile`, which has no account, and the tests run in the **tier
profile**, `OutlookAI-Tier`, which has two. A change of profile is a restart of Outlook.

### 1.3 The stores, the two lists, and what every store holds

| Store | Name | In the census | Indexed list, on `OutlookAI-Indexed` | What is in it |
| --- | --- | --- | --- | --- |
| Hub | its account's address, `tier@vm.invalid` | yes | first | the hub population (68 items on the indexed guest, 56 on the other; section 3b) and whatever a run is writing. The store the tests write in |
| Bystander | an address, `bystander@vm.invalid` | yes, and a declared bystander | second | the bystander population (342 or 300 items). No test writes to it. It has no Inbox and no Sent Items, on purpose |
| Corpus A | a plain name | yes, and a declared bystander | last | 160,000 items, on the indexed guest alone (section 2.9) |
| Identity | its account's address, `identity@vm.invalid` | yes, and NOT a declared bystander | no | 8 items, and while they run the identity tests' drafts and the contact tests' contacts and folders (section 2.8b) |

The unindexed guest's corpus is in the corpus profile's own store, `Outlook Data File`, which the tier profile does not
mount. It is in no settings file: a declared bystander that the running profile does not mount is looked for, not found, and
refuses the tier.

**Two lists in the settings say two different things:**

* `expectedStoreDisplayNames` is the **watched** list: every store the tier profile mounts. The count tripwire censuses it,
  together with the bystander and delegate lists; the identity-draft grant is drawn from it; and `list_accounts`,
  `outlook_health`'s reachability check and the archive test are held to it.
* `indexedStoreDisplayNames` is the **indexed** list: the stores the index tests measure, in order. Each has to be in the
  search index with mail in it. When it is absent it means the watched list. When it is there it names watched stores only,
  never a delegate mailbox, and the hub is in it. It is empty on the unindexed guest, and there every index test refuses,
  where iterating nothing would pass (`LiveTestSettings.RequireIndexedStores`).

`T1/WatchedAndIndexedStoresTests` holds the loader's rules and, from the compiled code, which reader reads which list.

**The order of the indexed list matters.** Several index tests read its first entry, so the hub comes first: its population
has attachments, unread mail and senders. The exclude-subfolders measurement takes the first entry that is not the hub and
needs a folder with populated subfolders, which only the bystander has. `Testbed/host/New-LiveTestSettings.ps1` refuses
another order.

**Every indexed store but the corpus is named as an `.invalid` address.** The server lists the index's stores. The live tests
and the corpus tool first look for a store in a sample of 2,000 rows, which misses one of 300 items beside one of 160,000,
and then for mail addressed to it, which works only for a name shaped like an address (`T2/LiveIndexScopes.cs`,
`CorpusCommands.MeasureIndexCoverage`). Every population item is addressed to or sent from its store's owner for the same
reason. `.invalid` can never resolve (RFC 2606), so a wrong setting leaks no mail.

**The bystander is what the count tripwire can decide on.** In a run that may write, the tripwire leaves the hub out.
Where the hub is the only store it would count, find nothing and could find nothing, so the tier refuses to start (`NO STORE
THIS CENSUS WATCHES CAN PRODUCE A FAILURE`). The bystander has to be a store no test touches, and it holds a few hundred
items because the census then reads them one by one: up to 5,000 in a folder and 25,000 in a store. Each of the four folders
of the large corpus holds more, so a corpus alone falls back to bare counts.

**It has no Inbox, Sent Items, Drafts, Junk Email, Calendar, Contacts or Tasks, and nothing is to give it any.** It is also
the store that shows how the product does without them. A data file attached with `AddStoreEx` has Deleted Items and nothing
else, and `Store.GetDefaultFolder` **makes** some of the missing ones (Drafts and Junk Email) and answers with the file's
hidden root for the Inbox. So neither the product, the tests nor the generator asks that way: they look a default folder up
through the store's own designations (`SpecialFolders.Resolve`). The generator puts the population in visible stand-ins
under the store's root instead: `OutlookAI-Corpus-Folder-6` for Inbox items, with two subfolders, `-5` for Sent Items, and
on the indexed guest `-9`, `-10` and `-13` for appointments, contacts and tasks. No test needs the bystander's Inbox.

**What the lists refuse, and what they do not:**

* **`bystanderStoreDisplayNames` declares a bystander.** It denies the store every kind of write and keeps it in the census,
  also when the watched list does not name it (`T1/TripwireBystanderStoreTests`). The hub is never in it.
* **A watched store that is not declared is one that tests write in beside the hub.** That is the identity store's shape: the
  identity tests make and delete drafts there, and the contact tests contacts and a folder of their own. Left undeclared, a
  corpus would get them, so every corpus a profile mounts is declared.
* **The tier refuses in one case only**: when no watched store is left that is not the hub and is denied every write,
  because the census could then fail on nothing (`TripwireWatchSoundness`).
* **On a guest, name every mounted store in the watched list as well**, declared bystanders included: `outlook_health` and
  `list_accounts` are held to that list alone. The renderer holds a guest to it.

### 1.4 Mail accounts that deliver to the machine itself

**Why there is an account at all.** `NewDraft` looks an `Account` up by its address and refuses when none matches, so
without one no draft, update, discard, HTML or send test could run.

**Why it points at `127.0.0.1`.** With a server that cannot be reached, mail a test sends stays in the Outbox, the sweep
after the run covers the Outbox, and every later run would fail on it. So the guests have a mail server of their own,
Inbucket, which takes what Outlook sends and hands it back over POP3 (section 2.7). The tests that send
(`Requires=Transport`) run on a guest as they are written, and mail that stays in the Outbox is a fault in the sending path,
as it would be anywhere.

**Send nothing on a guest before `Testbed/guest/Install-MailSink.ps1 -Verify` has said `SINK-READY`.** The mail would wait
in the Outbox, and the tier's Outbox check then refuses every run until it is taken away, through the suite's own helpers
and never from a shell (mailbox-safety rule 1). `SINK-READY` does not say that Outlook logs in: that needs the stored
password (section 2.7).

---

## 2. What stands behind the build steps

The steps, in order and with every line to type, are in `Testbed/README.md`: section 1 for the two Outlook guests, 1c for
the build VM, 1d for the Exchange VM. This section says what each part is, why it is so, and what goes wrong without it.

### 2.1 The hypervisor and the guest

* **Hyper-V, generation 2, Secure Boot and a virtual TPM on.** An Outlook guest has 6 virtual processors, 12 GB of startup
  memory with dynamic memory on, and a 128 GB disk. Checkpoints are Standard ones, which keep the memory, so a restore
  resumes a running machine in seconds.
* **No network.** Nothing on an Outlook guest or a build VM needs one after the build, and a machine with a mail server on
  it and a way out is an open relay. `OutlookAI-Exchange` alone has internet (section 4.4).
* **Logged on by itself, no lock screen, no sleep.** Outlook never finishes starting in session 0, where PowerShell Direct
  lands, so everything that drives it runs as a scheduled task in the console session
  (`Testbed/guest/Register-InteractiveTask.ps1`).
* **Time zone and formats are set on purpose**: W. Europe and the Dutch formats, a user's ordinary setting. Outlook reads a
  date in a DASL filter in the machine's own format, so a day-first date typed by hand on such a machine quietly returns the
  wrong rows. The corpus tool and the product write their dates year-first.
* The guests have Windows PowerShell 5.1 and no PowerShell 7.

**The first checkpoint is taken by `Testbed/host/New-TestbedVm.ps1 -CompleteInstall`, never by hand.** The answer disc holds
the guest password in clear text. A checkpoint taken with the disc in the drive refers to its file, and then the file cannot
be deleted without breaking a restore of that checkpoint. So the script ejects both discs, takes `CP-01-WIN-CLEAN`, makes
sure that it holds no disc, and only then deletes the answer disc. While a machine or a checkpoint still refers to that file
it deletes nothing, and names which.

### 2.2 Office

* **Classic Outlook, 64-bit.** The new Outlook has no MAPI and no `Outlook.Application`; the configuration leaves it out.
  Windows Search's OLE DB provider, `Search.CollatorDSO`, needs a 64-bit host. Whether Office itself has to be 64-bit is
  untested.
* **16.0.17932.20884, `ProPlus2024Volume` on `PerpetualVL2024`, with no product key and with updates off**
  (`Testbed/media/office-ltsc2024.xml`). An update would change what a checkpoint holds without a word.
* **The first-run dialogs and Outlook's own prompts are answered by policy before Outlook ever starts**
  (`Testbed/guest/Set-OfficeFirstRunSuppressed.ps1`, `Testbed/guest/Set-OutlookProgrammaticAccess.ps1`). An Outlook that
  shows a dialog cannot be driven, and no test can answer one.
* **Two things start with a program's first start, so `CP-02-OFFICE-INSTALLED` is taken before it**: Office's 30 days
  (`Testbed/MEDIA.md`, "The licence clocks") and the tier profile (section 2.5).

### 2.3 Toolchain, suite and add-in

**What a guest gets is made from one commit**, on the host: the server and the tools
(`Testbed/host/Publish-GuestPayload.ps1`, which builds the files of the checkout as they are, so start from a clean one), the
suite's source and every NuGet package it needs
(`Testbed/host/Publish-LiveTierPayload.ps1`, which restores the suite against those packages alone first, so a missing one
shows on the host), and the add-in (`Testbed/host/Publish-AddInPayload.ps1`). The source is a `git archive`, so no build
folder with the host's paths travels along. The add-in comes from the commit as well, and not from a released installer,
because it and the server agree about registry values through one file, `AddInServerContract.cs`: the guest compares the two
copies, and a difference is `BROKEN`.

* **The guest builds the suite itself.** The path of the server the stdio tests start is put in the test assembly at build
  time (`McpServerExePath`), so it is right on the machine that built it.
* **The index checks need a 64-bit host**: `Search.CollatorDSO` has no 32-bit form in the process.
* **Office LTSC 2024 does not register the VSTO runtime that the installer looks for** (`v4R` is absent, `v4` is there), and
  the installer installs it only when it is not silent. So the guest script installs it first, from `Testbed/MEDIA.md`'s
  file.

**The add-in goes in with `Testbed/guest/Install-OutlookAIAddIn.ps1`, in two phases at two levels**, because installing
needs an elevated task and an elevated Outlook never feeds the index (section 2.4). Each phase refuses the other's level:

| Phase | Level | What it does | Ends |
| --- | --- | --- | --- |
| `-Phase Install -Execute` | elevated | the VSTO runtime, the product's own installer, the trust entry, and a record of what it installed and when. Never starts Outlook | `INSTALLED-NEVER-RAN`, exit 2, and that is right |
| `-Phase FirstRun -Execute` | `-RunLevel Limited` | starts Outlook once over COM, without a window, reads that Outlook's own level, waits for the add-in's state and checks it | `ADDIN-READY`, exit 0 |

* **Trust is written, not clicked.** A self-signed certificate in TrustedPublisher does not stop the VSTO trust question,
  and on a guest nobody answers it. The script writes the entry the question itself writes:
  `HKCU\Software\Microsoft\VSTO\Security\Inclusion\<guid>` with `Url` and `PublicKey`, the key taken from the installed
  manifest.
* **What the tests read of the add-in** (`AddInRegistry`) is in `HKCU\Software\OutlookAI\Tuning`: `Initialized` and
  `Enabled`, each a REG_DWORD that is not 0, and `LastReconcileUtc`, a REG_SZ. The type counts as much as the value:
  `HealthReporting` takes a REG_QWORD 1 for "not managed".
* **The add-in writes nothing under `HKCU\Software\Policies`**: there a user has read access only, and a token that is not
  elevated cannot use the Administrators group, so a write there fails in an ordinary Outlook.
* **The install comes before the index state is set, the first run after it**: a first run that is not elevated puts Outlook
  in the index within a minute, unless the exclusion is there already. The add-in itself writes under HKCU alone and changes
  nothing of the index state.
* `LoadBehavior` 2 under `Addins\OutlookAI` means that the add-in failed to load; Outlook sets it. How long each load took
  is in `HKCU\Software\Microsoft\Office\16.0\Outlook\AddInLoadTimes\OutlookAI`. The first start after an install takes
  several seconds more.

**A checkpoint holds the add-in of the day it was made.** That is enough for the tests that read the registry. The tests
that drive the add-in need `-WithAddIn` (`Testbed/README.md` section 4c).

### 2.4 The guest's index state

`Testbed/guest/Set-OutlookIndexingDisabled.ps1` sets it, with `Testbed/guest/SearchCrawlScope.cs` beside it, with Outlook
closed, and before the corpus exists. `-Enable -Execute` puts this account's Outlook in the index: a search root and a user
INCLUDE rule for `mapi16://{SID}/`, and the policy `PreventIndexingOutlook` 0. `-Execute` takes it out: a user EXCLUDE rule,
the wait below, and then the policy on 1. Both go through the Crawl Scope Manager's API, ask the service afterwards, and
throw when it does not agree.

**An elevated Outlook never feeds Windows Search.** It writes no rule, pushes no item and reads
`Store.IsInstantSearchEnabled` False. The same Outlook started NOT elevated writes the root and the rule itself within
seconds, and pushes every item of its profile's stores. This is the trap behind most "the index never gets there":
`Testbed/guest/Register-InteractiveTask.ps1` starts a job elevated unless it is told `-RunLevel Limited`. So on the indexed
guest every Outlook is started not elevated, from the first one to the last; on the unindexed guest from the moment the
exclusion stands. Section 8, item 22, has what each level does.

What was measured, and the steps rest on:

* **A rule alone crawls nothing.** The index moves only while an Outlook runs that is not elevated. 20,000 items were in it
  8 to 10 minutes after such a start. It has finished when three things hold: the catalog's queues are at 0, its status is
  IDLE, and the row count stands still. `-Verify` asks for all three.
* **A restart loses the purge.** When a scope is taken out, the service removes its rows by itself: 20,048 rows in four and
  a half minutes. A restart of the service or of Windows in that time loses the work for good, and every row stays. So
  `-Execute` writes the rule, waits (`-PurgeMinutes`), and only then writes the policy and restarts the service. When rows
  outlived an exclusion anyway, `-Execute -RebuildCatalog` empties the catalog.
* **The exclusion holds against Outlook**: an Outlook that registers itself ran five minutes on top of it and left it
  standing, also after a reboot.
* **The policy alone is no exclusion.** The service goes on calling the scope in, and nothing is purged. It makes Outlook
  itself stop using the index, and on a guest that was never in the index it keeps an Outlook from registering. It is
  machine-wide, and Outlook shows a banner about it.
* **An administrator cannot write the crawl-scope keys in the registry**; only the service and SYSTEM can. Any other client
  of the API can write its own copy of the rules over them, and `RevertToDefaultScopes()` takes the rule away with nothing
  in its place. So the script reads the registry and writes through the API.
* **Delegate mailboxes have a policy of their own**, `PreventIndexingUncachedExchangeFolders`, with the opposite meaning of
  0 and 1.

**The Windows Search service is never stopped or disabled to make the unindexed guest.** "The index holds nothing of this
store" and "the index cannot be reached" are different paths in the product, and the tests there measure the first. Section 8,
item 21, keeps them apart. Only the tests of a broken search stop the service, for as long as they run
(`Testbed/README.md` section 4c, `-SearchServiceRequests`).

**The script changes nothing while Outlook runs**; `-Verify` may run beside it. Microsoft's warning: when the index state
changes while a data file is open, Outlook may start an installer to repair itself.

**Proof is the index's own answer, never the registry.** `-Verify` asks the product's own provider twice, `-SettleMinutes`
apart, for one row of anything, for rows of this account's Outlook, and for mail of any kind. Its verdicts:

| Verdict | Means |
| --- | --- |
| `INDEXED` | the scope is in, the rows are there and the three signs of a finished crawl hold at both readings |
| `UNINDEXED` | the catalog answers and holds no Outlook row. With a caveat under it when no rule exists: then nothing was excluded, there was never anything |
| `SETTLING` | still moving: ask again |
| `NO-INDEXER` | the service or its provider did not answer. Right after a boot that is normal, because Windows Search starts late: ask again |
| `NOT-IN-SCOPE` | Outlook is not in the crawl scope, and asking again will not help: start it NOT elevated, or run `-Enable -Execute` |

### 2.5 The Outlook profiles

| What | How |
| --- | --- |
| The tier profile and its POP3 account | `Testbed/guest/New-TierProfile.ps1 -Execute`, then Outlook's first start on the machine, then `Testbed/guest/Rename-OutlookStore.ps1` |
| A profile without an account | `outlook.exe /PIM <name>`. It opens with no dialog, calls its one store `Outlook Data File`, and does not change the default profile |
| A named data file in a profile that exists | `Testbed/guest/Add-OutlookPstStore.ps1`: `NameSpace.AddStoreEx`, then a rename of the store's root folder (section 2.6) |
| The default profile, without a question at the start | `Testbed/guest/Set-DefaultOutlookProfile.ps1`: the HKCU values `DefaultProfile` and `PickLogonProfile`, with Outlook closed |

* **The tier profile comes first, at Outlook's first start on the machine.** That start imports it, makes its data file and
  binds the account to it. Imported at a later start, the account has no store until the start after that one: restart,
  start Outlook once more, and run `New-TierProfile.ps1 -Verify` again, which fails by name until the account has its store.
  And on a machine without any profile `/PIM` also makes an empty profile called `Outlook` and makes that the default.
* **The profile's template names no data file.** Only a store that Outlook makes itself becomes the account's delivery
  store; a template that names one leaves `DeliveryStore` empty. Where Outlook makes it is `ForcePSTPath`, which
  `New-TierProfile.ps1` writes and reads back. It is a value of the user and stays, so the corpus profile's own store lands
  in `C:\OutlookAI-Tier` too.
* **An account-less profile made by importing a `.prf` stops on "Email Account Setup" at every start.** `/PIM` is the way.
* **Never make the Outlook key with `New-Item -Force`**: on a key that exists it deletes every value under it.

**Looking a default folder up can make it.** On a data file `Store.GetDefaultFolder` makes an Archive (39), Junk Email (23),
Drafts or a Sync Issues folder that was not there, and returns it as if it had been. So on a store that is not Exchange the
product and the tests look first whether it exists: the store's `PR_VALID_FOLDER_MASK` for Inbox, Outbox, Sent Items and
Deleted Items, and the entry ids designated on its Inbox for Drafts, Archive, Junk Email and Sync Issues
(`SpecialFolders.Resolve`). Three things follow on a guest:

* The hub has no Archive until something asks for one. `archive_mail` is the one path that may make it, and says so in
  `createdFolders`, so the first archiving test on a fresh guest finds `createdFolders` filled and the second one empty.
* `update_draft`, `discard_draft` and `move_mail` refuse when they cannot tell which folder is Drafts, Deleted Items or the
  Outbox (`drafts_folder_unreadable`, `TargetGuardUnreadable`, `item_folder_unreadable`, `TargetPathUnreadable`).
* A data file without an Inbox has its Drafts designated on its true root folder (section 8, item 25).

**Two prompts a rebuilder meets.** Every start on an account without a stored password asks for it on the screen ("Internet
Email - tier"); that does not block COM, but no mail is collected (section 2.7). And reading an address over COM can raise
"A program is trying to access email address information stored in Outlook", which blocks the call until somebody answers:
it comes back whenever Windows calls the antivirus out of date, as on a machine without a network.
`Set-OutlookProgrammaticAccess.ps1` answers it by policy; section 8, item 23.

### 2.5a `ImportPRF`

`New-TierProfile.ps1` and `Add-IdentityAccount.ps1` have Outlook import a `.prf` by pointing the registry value `ImportPRF`
at it. **Outlook takes the value away by itself within five seconds of the start that imports it.** If one ever stayed,
every later start would build the profile again from the file, and a store attached since would no longer be part of it: no
file deleted, and a corpus that seems gone. So nothing relies on it:

* `New-TierProfile.ps1 -Verify` takes away a value that stayed, but only once the import has happened: taken away earlier,
  the import never comes.
* `Testbed/guest/Build-Corpus.ps1`, `Testbed/guest/Reset-HubPopulation.ps1` and `Add-IdentityAccount.ps1 -Phase Mint` refuse
  while it is set, because each of them starts Outlook, or fills a store that a second import would detach.

**AutoArchive is off by policy in both profiles** (`Set-OfficeFirstRunSuppressed.ps1`). It moves items out of a data file by
itself, and to the census that looks like lost mail.

### 2.6 The stores

**What a script may do to a store, and what it may not:**

* **No script makes, deletes, moves or changes an item.** That goes through the tested helpers or the shipped tools
  (mailbox-safety rule 1).
* **A script may make a new, empty store on a guest**, once it has checked which machine and account it runs as.
* **A store that holds items is never attached by a script**, whatever made them. From there it is one step to a script that
  opens a real mailbox.
* **A store this testbed made may be attached to the guest's other profile as long as it is empty.** That is needed: the
  test data is built in the corpus profile and read in the tier profile, so every store that gets test data is mounted in
  both. So attach each store to its second profile straight after it is made, before anything is built in it. When a profile
  has to be built again around a store that is filled, add the store by hand in Outlook, with File > Account Settings > Data
  Files > Add.

**How a store gets its name.** `Store.DisplayName` is read-only, but it follows a rename of the store's root folder, `@`
included, and the account's delivery store keeps working. `Testbed/guest/Rename-OutlookStore.ps1` and
`Add-OutlookPstStore.ps1` do that. The name the index uses is the same one (section 8, item 24).

* **The hub is named exactly as its account's address**, because tests use the name as an address (`NewDraft(Hub, Hub,
  ...)`).
* **An account delivers into a store of its own, never into a corpus**: that could change how Outlook lists the corpus
  store, and the corpus tool then refuses it.
* **A file attached with `AddStoreEx` has almost no default folders** (section 1.3). The hub and the identity store have
  them all, because Outlook made each as the default store of a profile (section 2.8b).

### 2.7 The mail server on the guest: Inbucket

Inbucket 3.1.1, one program under the MIT licence, with SMTP on `127.0.0.1:25`, POP3 on `:110` and its web page, which
cannot be switched off, on `:9000`. It is the one program of a third party on the guests, by an exception to the
Dependencies rule of `AGENTS.md`. `Testbed/MEDIA.md` has the version, the hash and the lines that stage it.
`Testbed/guest/Install-MailSink.ps1` installs it, starts it, and runs the whole check; `-Verify` runs the check again at any
time, and `-Uninstall -Execute` takes it out.

**Why this one.** Two things decide it. Its POP3 takes any password and also none, where Mailpit and smtp4dev refuse one of
them, and an Outlook that asks for a password on an unattended guest hangs it. And it files each message under its
recipient, where the other two show every mail to every login: with two accounts on one server, the one that asks first
would take the other's mail, which looks like mail that never came. Beside that, it deletes at `QUIT` and keeps the message
numbers, as RFC 1939 says, it knows `TOP`, and its makers publish a hash of each release. It is not a Windows service, so a
scheduled task of SYSTEM starts it with Windows.

**Its settings** are `INBUCKET_*` environment variables, and a scheduled task cannot set those, so the task runs
`C:\OutlookAI-Sink\run-sink.cmd`, which the script writes and `-Verify` compares. Everything listens on loopback. Mail is
stored in files, so message ids are not used again after a restart. Uncollected mail goes after a day. Messages up to
10,240,000 bytes are taken. SMTP takes mail for any domain, with any sign-in or none.

**The rule every account on it has to follow: the POP3 user name is the address's part before the `@`, in lower case.**
`tier` for `tier@vm.invalid`, `identity` for `identity@vm.invalid`. The server takes the user name as the mailbox's name, so
with a wrong one nothing fails: the account reads an empty mailbox for ever, and every wait for mail runs out.

**Outlook has to hold a password, and the server does not care which.** Without one Outlook asks at every start and never
connects: the server's log shows no session at all. `Testbed/guest/New-TierProfile.ps1 -StoreSinkPassword -Execute`, with
Outlook closed, stores one for every account in the tier profile that uses this server, and `New-TierProfile.ps1 -Verify`
fails an account without it. It is the value `POP3 Password`, REG_BINARY, in the account's key under
`HKCU\Software\Microsoft\Office\16.0\Outlook\Profiles\<profile>\9375CFF0413111d3B88A00104B2A6676\`: a byte `0x02`, then the
password in UTF-16 with a zero at its end, sealed with DPAPI for this user. An administrator's reset of the guest password
destroys it.

**Reading its log.** `C:\OutlookAI-Sink\inbucket.log` is written 4 KB at a time, and a restart of the program loses what is
still in the buffer. So "nothing in the log" can mean "not written yet": read it after more has been logged.
`Install-MailSink.ps1 -LogLevel debug` shows each POP3 session: `read USER tier`, `read PASS`, `Processing deletes
mailbox=tier`.

**What `-Verify` proves**: the task and the launcher are what the script writes; the program owns its three listeners on
`127.0.0.1`; a message sent over SMTP comes back over POP3 byte for byte, lines that begin with a period and an attachment
included; one mailbox cannot see another's mail; numbers stay after `DELE`; a `DELE` without `QUIT` loses nothing; and after
a restart nothing deleted comes back. It uses two mailboxes of its own, so it may run while Outlook is open; it then leaves
the restart out. After the first install, restart the guest and run it once more: it says how many seconds after the boot
the server started.

**Ports.** When 25, 110 or 9000 is taken or reserved by Windows, `-Execute` says so and writes nothing. Pick others, and
carry them into the tier profile and the settings' `mailSink` block. **Make no firewall rule for it**: loopback traffic is
not filtered, so a listener that needs a rule listens to the outside. `-Verify` fails when a rule names it.

Read in its source, and no test meets it: `STAT` and `LIST` give sizes with LF line ends, `RETR` still serves a message
marked for deletion, and a single line over 64 KB ends a `RETR`.

### 2.8 The dummy account

`tier@vm.invalid`, POP3, made by `New-TierProfile.ps1`: incoming `127.0.0.1:110`, outgoing `127.0.0.1:25`, no encryption.

* **It delivers into the hub.** The tests read the hub's Inbox. When a POP3 account delivers somewhere else, a wait for mail
  runs out after minutes with nothing that says why.
* **No copy is left on the server**, so Outlook deletes what it collected and the server is empty after each test.
* **Mail leaves at once without a setting.** `Send Mail Immediately` under `...\16.0\Outlook\Options\Mail` is absent on the
  guests. A `0` there keeps mail in the Outbox until somebody presses F9.
* The tests ask Outlook to send and receive while they wait (`LiveInboxArrival`), so its interval does not matter.

### 2.8b The identity account

**What it is for.** Two tests draft from an account that is not the hub's:
`LiveDraftTests.IdentityDrafts_BusinessAccounts_RightStore_NeverDisplayed_DeletedImmediately` and
`LiveDraftOptionsTests.NewDraft_BusinessAccounts_BodyAboveTheirOwnIntactHtmlSignature`. Without such an account they iterate
an empty list and say `PROVED NOTHING:` with the reason. What they need of it:

* a real Outlook account, so that the draft can be pinned to it and read back;
* a store named as its address, because the tests use the name as the address;
* a delivery store of its own, because the draft has to land in that account's own Drafts;
* a signature for new mail on the ACCOUNT (`Testbed/guest/Set-AccountSignature.ps1`, which calls the shipped
  `manage_signature`). It is ordinary user data: no name that begins with `OutlookAI-McpTest-`, and the signature snapshot
  requires it to come back unchanged;
* its store in the watched list and **not** in the bystander list. A declared bystander is refused every write, and that
  would empty the tests' list again.

**How it is made, and why in phases** (`Testbed/guest/Add-IdentityAccount.ps1`; `Testbed/README.md` section 1 step 7 has the
lines). The phases alternate between Outlook closed and Outlook running, and the script starts and stops no Outlook itself:

1. `-Phase Mint` prepares a profile of its own, `IdentityMint`, and Outlook's start on it makes a store with every default
   folder, a real Inbox included. A file made with `AddStoreEx` has none, and an account bound to one delivers into its
   hidden root, where nothing shows the mail. `-Phase CaptureMint` records the new file, which then gets its name.
2. `-Phase Import` adds the account to the tier profile. A `.prf` binds an account to the profile's default store and to no
   other.
3. The minted store is attached to the tier profile while it is empty. `-Phase CaptureStore` reads its ids, and refuses a
   store without an Inbox of its own.
4. `-Phase Bind`, with Outlook closed, writes those ids into the account's `Delivery Store EntryID` and `Delivery Folder
   EntryID`, the two values in which Outlook keeps the binding. This is the one step Microsoft does not document:
   `Account.DeliveryStore` is read-only.
5. The password is stored for this account too (section 2.7), and `-Phase Verify -TrySmtpAddress` reads the whole state over
   COM.

The mint profile stays on the guest, and nothing opens it again. `-Phase Mint` refuses while an `ImportPRF` is pending.
`Set-OutlookProgrammaticAccess.ps1` has to have run before, or `CaptureStore` blocks on a prompt.

**`Testbed/live-test-settings.example.json` shows a machine without this account**: the smallest one the tier admits, with a
hub, a bystander and a corpus. `T1/IdentityDraftCoverageTests` reads it to hold what such a machine says. Do not add the
fourth store to it.

### 2.9 The seed corpus

The corpus is a large, generated store: what the index tests are timed against, and a bystander the count tripwire watches.
It is built in the **profile without an account** (section 1.2) by `Testbed/guest/Build-Corpus.ps1`, with the generator
`McpServer/OutlookAI.RemediationTools`; on a guest that is `C:\OutlookAI-Q5\tools\OutlookAI.RemediationTools.exe`, staged by
`Testbed/host/Publish-GuestPayload.ps1`.

**`Testbed/README.md` has the rest**: section 1, step 8, the command for each guest, and section 3 the values of both
corpora, what stops a build, what to look at when a probe fails, and the rules for the manifest. `Testbed/testbed.json`
records the values under `corpusIdConvention.assigned`. What stands behind them:

* **Look at a plan before anything is built.** `corpus-plan` opens no Outlook and runs on the host:

  ```
  dotnet run --project McpServer/OutlookAI.RemediationTools/OutlookAI.RemediationTools.csproj -- corpus-plan --corpus-id vm-indexed --seed 7777 --anchor 2026-10-03 --count 160000
  ```

* **Without `-Execute` the script stops after the plan** and probes nothing, because both probes create items. It can be
  resumed: it builds the numbers the manifest lacks. It wants an Outlook that has run for 180 seconds, and `-SkipPreflight`
  does not skip the check for a pending `ImportPRF` (section 2.5a).
* **On the indexed guest it runs NOT elevated**, as Outlook does, or the index does not follow (section 8, item 22).
* **Attach the corpus store to the tier profile while it is still EMPTY**, and build after that, because a store that holds
  items is not attached by script (section 2.6). The corpus of the unindexed guest is the store the corpus profile was made
  with, and the tier profile does not mount it.
* **The census can be run on its own**, and only reads:

  ```
  C:\OutlookAI-Q5\tools\OutlookAI.RemediationTools.exe corpus-census --store "Corpus A" --allow-store "Corpus A" --corpus-id vm-indexed --seed 7777 --anchor 2026-10-03 --count 160000 --manifest C:\OutlookAI-Q5\corpus-vm-indexed.jsonl
  ```

* **When the manifest is lost**, `corpus-reindex` makes one from the store, and a person looks at the result. Nothing else
  can take the corpus away again, so keep a copy outside the guest.
* **What it costs**: 160,000 items are 1.77 GB of text in a data file of 8.5 GB. 20,000 are 225 MB of text and a quarter of
  an hour. Take a checkpoint before the build, and one after it, before anything is measured.

### 2.10 The settings files

**On a test guest the file is rendered, never written by hand.** `Testbed/host/New-LiveTestSettings.ps1 -VMName <guest>`
makes it on the host from `Testbed/live-test-settings.template.json` and the guest's part of `Testbed/testbed.json`
(`liveTestSettings.<VMName>`), writes it into the ignored `.work/`, and prints the `Testbed/host/Copy-ToGuest.ps1` line that
puts it at `C:\OutlookAI-Q5\src\McpServer\OutlookAI.McpServer.Tests\live-fixtures\live-test-settings.json`, where the guest
builds the suite. The runner for live runs does all of this itself.

* It refuses a value that is still a placeholder, and everything the table below forbids.
* It never writes into a `live-fixtures` directory on the host, however the path is spelled: a hand-written file may stand
  there.
* **What it cannot check is that the guest's tier profile mounts every store the file names, under exactly those names.** So
  the values are read off the guest over COM.

The file is ignored by git and stays so: it names real stores on a machine that has them, and this repository is public.
Without it the live tier refuses to start. `Testbed/live-test-settings.example.json` shows a whole one.

| Field | What it is | Required |
| --- | --- | --- |
| `machineProfile` | `Portable` on the Outlook guests, `ExchangeGuest` or `ExchangeTestAccount` on the Exchange VM (section 4.4a), or `Production`, which refuses every live test. Absent means `Production`. | no |
| `testHubStoreDisplayName` | The store the suite may write to, by the name Outlook shows. It is also used as an address. | **yes** |
| `hubPopulationManifestPath` | The path on the guest of the hub population's manifest. `LiveIndexSearchTests.Staleness_SelfReportsPlausibleFrontier` reads its anchor and fails on a hub that is too old to test with (section 3b). Blank is refused. | on the Outlook guests |
| `expectedStoreDisplayNames` | The **watched** list: every store the tier profile mounts, the hub included. Read by the count tripwire, the permission for identity drafts, the checks of `list_accounts` and `outlook_health`, and the archive test. | **yes** |
| `indexedStoreDisplayNames` | The **indexed** list: the stores the index tests measure, in this order: the hub, the bystander, the corpus (section 1.3 says why the order matters). Each is also watched, and none is a shared mailbox. Absent means the same as the watched list. Empty only on a `Portable` machine, and there every index test refuses. | no |
| `bystanderStoreDisplayNames` | Stores every write must be **refused** in. A store named here is counted by the tripwire even when the watched list leaves it out; the renderer requires it in both, because `outlook_health` and `list_accounts` read only the watched list. Never the hub. | no |
| `expectedDelegateStoreDisplayNames` | Shared mailboxes: watched, never written, and their folders may come and go. Empty on the Outlook guests. | no |
| `probeTerm` | A word that stands in every indexed store and in one text attachment of the hub: `invoice`, the generator's `CorpusPopulation.ProbeTerm`. Empty on a guest without an index. | `Production` only |
| `subjectOnlyProbe` | A folder whose mails have a word in the subject and not in the body: `storeDisplayName`, `folderPath`, `subjectTerm`, `senderFragment`. On the indexed guest the hub's Notices folder; `corpus-plan --population hub` prints the values. | `Production` only, all or none |
| `delegateNestedFolderProbe` | A folder of a shared mailbox that Outlook shows nested and the index lists flat. | never |
| `corpus` | Which corpus the machine has: six fields and `windowDays`. | no, all or none |
| `mailSink` | The mail server on the guest itself: submit `127.0.0.1` port 25, retrieve `127.0.0.1` port 110, `connectTimeoutMs`. **Absent can mean two things**: this machine has real transport, or it has none. Nothing in the file tells the two apart, so a guest declares it, once `Testbed/guest/Install-MailSink.ps1 -Verify` has said `SINK-READY`. | no, all or none |

A block that is there must be **complete**: three fields out of four read as set and work as absent.

`windowDays` names the windows the machine asks its corpus about, and the fixture refuses the whole tier when one of them
has emptied. Left empty it means all of them, the window of one day included, and that would ask for a new corpus every day.
The indexed guest names 30 and 60.

### 2.11 Checkpoints

**The checkpoints a runner restores.** Every machine of a pool has them under the same name:

| VMs | Checkpoint | Recorded in `testbed.json` |
| --- | --- | --- |
| `OutlookAI-Build`, `-Build2`, `-Build3` | `CP-04-SDK11-TEST-READY-UTC` | `buildVm.runnerBaseCheckpoint` |
| `OutlookAI-Indexed`, `-Indexed3` | `CP-24C-FROZEN-CLOCK` | `frozenClocks` |
| `OutlookAI-Unindexed`, `-Unindexed3` | `CP-18B-FROZEN-CLOCK` | `frozenClocks` |
| `OutlookAI-Exchange` | `CP-12B-WINDOWS-UPDATED` | `exchangeVm.checkpoints`, the last one |

`OutlookAI-Unindexed3` holds one more, `CP-18B-OFFICE2021`: the same guest with Office LTSC 2021. A run starts from it only
when it is named (section 4.7a; `frozenClocks`, `otherCheckpoints`).

**What the two frozen checkpoints hold, and the step of `Testbed/README.md` section 1 that makes it:**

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

A run brings its own suite, settings file, guest scripts and, with `-WithAddIn`, add-in, so the commit these were made from
does not matter to it.

**What they hold beside that, and nothing reads**: a data file `throwaway@vm.invalid`, the .NET SDK 10.0.401, folders with
other copies of the suite, and on the indexed guest a corpus of 20,000 items in the corpus profile's `Outlook Data File`.
**What a machine built from nothing has and these do not**: AutoArchive is off (step 4b), and the hourly clock check is off
in the checkpoint itself (step 9a). On these the runner switches it off after every restore (section 4.5c).

They were taken with the VM running or saved, because such a checkpoint resumes in seconds. Other checkpoints on these
machines are points to build on from; no script restores them, and a clone has none.

* **Never remove a checkpoint that a runner restores before its replacement exists and is named in `testbed.json`** and
  wherever else a script names it, in one commit. The runners refuse without it.
* **Hold the machine's lease** (`Testbed/host/Set-TestbedLease.ps1`) while you take, restore or remove one.
* **Remove one with `Remove-VMSnapshot`, never by deleting an `.avhdx`.** Hyper-V then merges its disk into the next one,
  which takes some 10 to 25 seconds: wait until the VM's status says it is done before you release the lease or start the
  VM.
* **Look first whether another branch still names it**, with `git grep` over the branches and not only over your own
  checkout.

---

## 3. Keeping the corpus usable

**A corpus goes out of date without a sign.** It is generated against a fixed anchor, and a test that asks about "the last N
days" selects against the clock. Weeks later a window of seven days selects nothing, and every test that asks about it still
**passes**, because nothing is a valid answer about an empty window. The suite goes on reporting that it measured.

**The check is `corpus-verify`.** It opens no Outlook and runs on the host: it counts what each window selects now against
what it selected at the anchor, and fails when a window under test has emptied.

```
dotnet run --project McpServer/OutlookAI.RemediationTools/OutlookAI.RemediationTools.csproj -- corpus-verify --corpus-id vm-indexed --seed 7777 --anchor 2026-10-03 --count 160000 --manifest <where Copy-FromGuest.ps1 put it>\corpus-vm-indexed.jsonl --window 30 --window 60
```

It goes by the host's clock, so what it says of a frozen guest's corpus is how old that is today.

The live tier makes the same check before its first test, by the guest's own clock, from the settings' `corpus` block, and
refuses to run when it fails.

**On the two Outlook guests a corpus does not age**, because their clocks stand still just after it was built (section 4.5).
On a guest that keeps real time, and before a new frozen checkpoint with a later date, it is built again with a newer
anchor: `Testbed/README.md` section 3, "A stale corpus is built again". Three things beside that:

* The manifest's name stays `corpus-<corpusId>.jsonl`, without a date in it, because `Testbed/host/Copy-FromGuest.ps1`
  collects that pattern and nothing else. To keep the old manifest, move it aside first.
* The index reads the whole store again. Let it finish before you measure.
* A restore of a checkpoint puts the corpus back to the day the checkpoint was taken. So on a guest that keeps real time,
  build it again after every restore.

---

## 3b. Keeping the fixture populations usable

**What a population is.** A small, fixed set of items that the corpus generator builds into a store the corpus cannot serve:
`corpus-build --population hub|bystander|identity`. It has the same guards, the same `[OutlookAI-Corpus]` tag, the same
manifest and the same teardown. What it adds is what the corpus leaves out: senders and recipients, attachments,
conversations with more than one mail, subfolders, and every item addressed to or sent by the store's owner, which is what
lets the index find a small store at all (section 1.3).

| Population | Built into | Items | What it carries |
| --- | --- | --- | --- |
| `hub` | the hub | 56; 68 with `--all-kinds` | Four conversations of four, over Inbox and Sent Items; the newest mail is one minute older than the anchor. Sixteen received and six sent single mails, and six mails in `Inbox/OutlookAI-Corpus-Folder-Projects`. Eleven attachments: PNG, `.ics`, `.eml` and text, three of them on one mail, with the probe word `invoice` in one text attachment and in its mail's body. Read and unread mail. Twelve mails in `Inbox/OutlookAI-Corpus-Folder-Notices`, all from `Noticebot Relay <noticebot@alerts.invalid>` and nobody else, with `bulletin` in every subject and in no body. |
| `bystander` | the bystander | 300; 342 with `--all-kinds` | Six conversations of three; 160 received and 50 sent single mails over two years, one received mail in eight with an attachment; two subfolders, `-Projects` (40) and `-Suppliers` (32), under the folder its received mail is in. Every folder is small enough for the tripwire to read item by item. |
| `identity` | the identity account's store (section 2.8b) | 8 | Five received, three sent. With them the index knows the store, and `outlook_health` does not report it missing. |

`--all-kinds` adds appointments, contacts and tasks, four of each in the hub (items 57 to 68) and fourteen of each in the
bystander (301 to 342). The indexed guest's populations have them, the unindexed guest's do not.
`LiveOrderKeyCollationTests` needs them, and it runs only where there is an index. What they rest on, measured:

* **In a data file Outlook gives every appointment, contact and task a delivery time at its first save, and refuses to
  remove it.** The object model and the folder's table both show it.
* **The index takes the received date of an appointment and a task from that property, and gives a contact none.** So the
  contacts are the rows without a received date that the collation tests read. The appointments and tasks get a planned
  delivery time older than every mail of the population, so they never become its newest rows. `corpus-indexed` is not
  complete until the index shows them at the planned instant.
* There are no drafts among them: the first save of an unsent mail always lands in the Drafts of the profile's default
  store, and a population is never built into that.

The bystander is made by `AddStoreEx` and has no Inbox, Sent Items, Calendar, Contacts or Tasks. Its items go into visible
folders under the store's root that stand in for them: `OutlookAI-Corpus-Folder-6` (172 received mails, with the two
subfolders), `-5` (56 sent), and with `--all-kinds` `-9` (appointments), `-10` (contacts) and `-13` (tasks).
`LiveFolderScopeTests` measures its "without subfolders" on `-6`. A stand-in that is already there is used again, by its
name.

**The ids and seeds are assigned** in `Testbed/testbed.json` under `corpusIdConvention.populations`: `hub-indexed` 8181,
`bystander-indexed` 8282, `identity-indexed` 8383, and the same seeds for `-unindexed`. The anchor of a population is on the
first line of its manifest, and that of the two frozen hubs in `frozenClocks` as well. `corpus-plan --population hub --store
tier@vm.invalid ...` shows one on the host; `--store` is required, because its name is the owner every mail is addressed to,
and a `--count` other than the population's own is refused.

### Building them the first time

`Testbed/README.md` section 1, steps 8a and 9a, has the commands. Every store that gets a population is mounted in both
profiles: built in the one without accounts, read in the tier profile, and attached to the second one **while it is still
empty** (section 2.6). So the order is: make the stores in the tier profile; make the corpus profile the default and restart
Outlook; attach each store there by its path; build; go back to the tier profile; and on the indexed guest wait for
`corpus-indexed`.

**What the build's output must say before it goes on:**

* the store and profile lines accepted, `profile accounts: 0`;
* `Cross-store residue sweep`, before and after the probes: no probe item in any other store, and no line with `NOT READ`;
* `== placement probe ==`: `target store: NOT the profile's default store`, the target folder, and for `PostAsNote`
  `visible=True store=target ... usable=True`. In a store that is not the profile's default, only that way keeps an item's
  first save in the store: every other one saves it into the default store's Drafts first, says `store=OTHER` and is
  refused;
* the date probe verified, and `== enrichment probe ==` with sender, recipients, attachment and conversation index written;
* with `--all-kinds`, `== undated probe ==`: each kind with `folder=True inFolder=True tag=True class=True
  inTargetStore=True`.

There is no override for a probe that fails. Were `PostAsNote` ever refused too, the way left is a profile of its own in
which the target is the default store, made with `OUTLOOK.EXE /PIM`. After the build the census reads every item back
(sender, recipients, attachments, conversation, class and date) and fails on any difference.

A store that two profiles mount from the same path gives the index one scope and one reading, not two.

### The hub's age, and building it again

`LiveIndexSearchTests.Staleness_SelfReportsPlausibleFrontier` checks that the newest time the index reports is not in the
future. That catches a product that takes local time for UTC only when the hub's newest mail is younger than the guest's
offset from UTC. So the test reads the hub's anchor from the manifest and **fails on a hub older than that offset less five
minutes**: 115 minutes in summer, 55 in winter. On a frozen guest every run finds the hub as old as it was in the
checkpoint, minutes. When the test fails there, the guest's clock has moved (section 4.5). Never build the hub again for a
run.

**For a NEW frozen checkpoint** (section 4.5) the hub is built again just before it, with
`Testbed/guest/Reset-HubPopulation.ps1 -Execute`, through `Register-InteractiveTask.ps1 -TimeoutSeconds 3600`, and on the
indexed guest with `-RunLevel Limited`: an elevated Outlook never feeds the index, and the script refuses to run elevated
there. It reads the hub, the manifest and the seed from the guest itself, and then:

1. refuses a `Production` profile, a manifest of another population or store, a running Outlook and a pending `ImportPRF`;
2. makes the profile without accounts the default, starts Outlook and waits 180 seconds;
3. removes the old population by the anchor in its manifest, and requires that none of it is left;
4. moves the old manifest to `hub-history\<id>.<anchor>.jsonl`;
5. builds the population against the present second, with all kinds where the hub is indexed and with none where it is not;
6. closes the Outlook it started. When a dialog keeps Outlook open, it stops and says so: restart the guest, then run it
   with `-SkipRebuild`;
7. makes the tier profile the default, starts Outlook on it NOT elevated, and on the indexed guest waits until the index
   holds the whole population;
8. prints the newest item's time and how many minutes the frontier test has left.

That takes about six and a half minutes, and with a not elevated Outlook the index is complete at the first question. Each
time leaves two empty folders in the hub's Deleted Items, because Outlook moves a deleted folder there; the teardown says
`folders moved to Deleted Items 2`, and no test sees them.

The bystander and the identity population have no such clock: no test reads how old they are.

---

## 4. Running the tier

**The run lines stand in `Testbed/README.md` section 4c, and only there**: one call of
`Testbed/host/Invoke-LiveTierOnGuest.ps1` per run. Section 4e has the runs on the Exchange VM. Every run does the following
itself, and a run by hand must too: restore the frozen checkpoint, stage the commit, check the clock with
`Testbed/host/Set-GuestClockFrozen.ps1 -Verify`, start Outlook NOT elevated on the tier profile, and run the suite NOT
elevated with the opt-in of that one run. No restart and no rebuild of the hub comes in between.

**The filter of a whole run** on the indexed guest:

`Category=Live&Requires!=DelegateStore&Requires!=CachedExchange`

and on the unindexed guest, which has no index by design (section 1.1):

`Category=Live&Requires!=DelegateStore&Requires!=CachedExchange&Requires!=SearchIndex`

`McpServer/OutlookAI.McpServer.Tests/T2/LiveRunFilters.cs` derives both from the capabilities section 5 lists, and
`T1/LiveTierInventoryTests` fails when a copy of one, this text included, differs. `Requires!=X` means that no value of
`Requires` on the test equals X.

**Do not add `&Requires!=IdentityAccount` to quieten a machine without an identity account.** The two tests that carry it
then still run, go through an empty list and print `PROVED NOTHING:` with the reason. That line is the only record that the
identity drafts are not tested on that machine; without the two tests the run reports a clean pass. Section 2.8b has the way
to make the account.

**One class or one test**: give the runner `-FilterSuffix '&FullyQualifiedName~LiveDraftTests'`. The guards of those tests
work as in a whole run: the count of every store before and after, the health check, the corpus's freshness, the mail
server's reachability and the sweep. But not every test has all of them, so a narrow run may pass without the lines of the
count, the sweep or the ledger: look which of them `summary.txt` has.

**What a filter selects, without running anything**: `dotnet test <csproj> --list-tests --filter "..."` discovers and does
not execute, so it is safe on any machine.

No live test runs on the maintainer's workstation (`Testbed/README.md` section 4d), and the suite without `Category=Live`
runs on a build VM (section 4.3).

### 4.1 What a good run looks like, and what the Outlook guests do that surprises

**Read the reason behind every `PROVED NOTHING:`.** Section 6 names the ones that are no fault. In a run without `-WithAddIn`
the tests that drive the add-in's pane say it too (`Testbed/README.md` section 4c). Any other is a test that lost what it
reads.

**What the census shows there**: on the unindexed guest 3 stores, about 30 mail folders and some 310 items read one by one.
On the indexed guest the corpus is counted in half a second to a little over a second, and never read item by item. The note
`folder newly enumerated` for the hub's `Archive` is normal: a test made that folder.

**Outlook, seen from another process:**

* **An Outlook started by COM (`OUTLOOK.EXE -Embedding`) is not in the Running Object Table.** `GetActiveObject` fails, and
  `New-Object -ComObject Outlook.Application` at the same integrity level attaches to it. An attach to an Outlook that was
  started as a program starts a second `OUTLOOK.EXE -Embedding` for a few seconds.
* **An elevated program cannot attach to a not elevated Outlook, nor the other way round.** On the indexed guest Outlook
  always runs NOT elevated, because only that one feeds the index (section 8, item 22). So every step that talks to it goes
  through `Testbed/guest/Register-InteractiveTask.ps1 -RunLevel Limited`.
* **A dialog swallows `Application.Quit()`**: the call returns and Outlook stays. `Testbed/host/Restart-Guest.ps1` looks for
  dialogs first and names them.
* **When the last visible window closes, Outlook 2024 quits by itself**, and raises `Application.Quit`.
* **Objects that hang on another object have to be held and released by the test**: a table's column, a Word bookmark, an
  attachment. Left to the garbage collector they are released inside Outlook later, and Outlook then crashes somewhere else
  on a damaged heap. `T1/ComChildObjectReleaseTests` holds the code to it.

**The guard prompt.** "A program is trying to access email address information stored in Outlook" comes when Windows
Security Center calls the antivirus out of date, and also without that in the first minutes after a boot. The call that
raised it hangs until somebody answers. The Outlook guests have the policy that keeps it away
(`Testbed/guest/Set-OutlookProgrammaticAccess.ps1`, whose `-Verify` presses Deny on one that comes all the same, and fails);
on the Exchange VM section 4.4 has the way. One that stands in a run is for a person to answer, on the guest's screen.

**The index check on the large corpus takes its time.** `Set-OutlookIndexingDisabled.ps1 -Verify` counts every Outlook row
in the index, about 70 seconds for 180,000 rows, and gives the count 900 seconds. A query with ADO's own limit of 30 seconds
fails there with `0x80041607`, and a probe that fails reads as `NO-INDEXER`.

**What the index says about rows without a date**: Windows Search sorts a row without `System.Message.DateReceived` last
under `DESC`, and every folder has such a row too (`kind:folder`). Arrival times in the index are whole seconds.

### 4.1f The clock of a guest without time synchronisation

With Hyper-V's time synchronisation off, and the Windows time service not running:

* the clock stays where it was set, and stops while the VM is saved;
* every restore of a checkpoint brings back that checkpoint's instant, and the setting travels with the checkpoint;
* **a cold boot gives the host's date and time**, plus the offset the guest last wrote, and a restart of Windows inside the
  guest keeps its offset but may set the clock. So a frozen guest is never restarted in a run;
* signed files stay valid on an old clock.

Hyper-V's own hourly look at the clock is the exception (section 4.5c).

### 4.3 The build VM

`Testbed/README.md` section 1c has how it is built and used: no Office, no mailbox, no mail server, no network, and the
suite without `Category=Live` and the scripts' self-tests run there.

**What decides a run's verdict.** The guest's `run.json` and the suite's TRX file, wherever they came back: in the guest's
zip, or one by one when it left none. An error on the host's side after that is a note beside the verdict. A log or a result
that another program holds open is waited for. A TRX file of a run that stopped halfway counts for the tests it shows as
failed, and never for a pass. "Not tested", exit 3, is left for a run from which neither came back.

**What the runner rests on, in Hyper-V:**

* A checkpoint applied to a RUNNING VM resumes it at once. So at its end the runner restores the base and then saves the VM;
  restoring alone would leave it running and holding its memory.
* A `VirtualMachine` object keeps the state it was read with, so every wait asks for the state again, by the VM's id.
  `Get-VMSnapshot` right after `Checkpoint-VM` may not list the new one yet.
* A new VM gets dynamic memory; `New-TestbedVm.ps1 -StaticMemory` fixes it. A new Windows runs no script at all, so every
  session sets the execution policy for its process first.

About 200 tests take the branch "Outlook is not running" here and may take the other one on a workstation. Both pass. The
suite runs in session 0: nothing in it needs a desktop.

### 4.3a The build VM runs in UTC

A test that depends on the machine's time zone fails there and not on a machine in W. Europe. The reverse cannot be seen in
UTC, so the tests that can read the machine's zone run a second time in W. Europe (`Testbed/README.md` section 1c).

`Set-TimeZone -Id UTC` is set before the base checkpoint, with a restart after it, because a .NET process keeps the zone it
started with. Windows' automatic time zone service, `tzautoupdate`, is off. The runner asks the guest for its zone and
refuses any but `testbed.json`'s `buildVm.timeZone` before it copies anything in. `GMT Standard Time` is refused too: it
reads like UTC and keeps British summer time.

### 4.4 The Exchange VM: what it is, and what keeps its real mailbox safe

`OutlookAI-Exchange` holds two Microsoft 365 mailboxes in one Outlook profile, both cached and indexed. `Testbed/README.md`
section 1d builds it, and section 4e runs it. It is the one test VM with internet, and the one whose clock is real.

| Role | What it is | What may happen in it |
| --- | --- | --- |
| The hub: the test account, `hub@exchange-vm.invalid` in this repository | A Microsoft 365 account of its own, for tests | Everything a test does. Nothing is kept there between runs, except the eight mails between the first two runs of section 4.21 |
| The bystander: `bystander@exchange-vm.invalid` | **A real mailbox with real mail** | **It is only read.** Before and after every run the tripwire counts every folder of it, and compares the mail one by one in each folder it can list whole |

**No address stands in this repository.** `Testbed/testbed.json` names each account by a placeholder, its role and its
`credentialFile`. The address is that ignored file's `account` field: `New-LiveTestSettings.ps1` and
`Invoke-ExchangeSignIn.ps1` read it on the host, and nothing is decrypted for it. Before every baseline
`T2/LiveMailboxIdentity.cs` refuses the tier unless an account signed in on the guest carries the hub's name and delivers to
that store, and every watched store is there exactly once.

**What writes on a mailbox at Microsoft cannot be taken back.** A checkpoint restores the VM's copy and nothing on the
server. So the rules of writing there are in code (profile `ExchangeTestAccount`):

1. **Only the hub is written in**: `StoreWriteAllowlist` grants it alone, and no identity draft anywhere.
2. **Every address is the test account's own**, one of its plus addresses, or a name that cannot resolve and carries the
   run's marker. `RecipientAllowlist` decides; the test helpers, the product inside the tests (`LiveRecipientGuard`) and the
   client of the MCP server (`T3/StdioHubOnlyGate`) ask it before anything is saved or sent.
3. **Everything a run makes carries the tag `[OutlookAI-McpTest]` and the run's own marker**, `oair` and fourteen digits.
   The host writes the marker into `C:\OutlookAI-Testbed\exchange-runs\ledger.jsonl` before the suite starts, and a run
   without one is refused.
4. **A reply, forward, send, move, archive, discard or open touches only the run's own items in the hub.**
5. **The sweep deletes by tag AND recorded marker**, never by a pattern in a subject: from Drafts, Inbox, Sent Items,
   Outbox, Junk Email, the Sync Issues folders, Contacts and Calendar, then Deleted Items. Test folders go first, the
   deepest before the others, and only while all they hold is a recorded run's: with anything else in it a folder stays and
   the run fails. What could not be read counts as still there.
   It then does the same in the mailbox as the server holds it (`T2/ServerCopySweep.cs`), because Outlook shows only the
   VM's copy. Exchange keeps what was purged in the hidden Recoverable Items folder for its retention period.
6. **An aborted run's items go with the next run**, which finds its marker in the ledger. A tagged item of no recorded run
   refuses the run before it starts.
7. **No population is kept there.** A test makes what it needs, and the sweep takes it away.
8. **No mail of the real mailbox may leave its folder**: an item that departs fails the run, and new mail is noted.

**The test account is on this VM and on no other.** A Microsoft 365 sign-in needs the internet and the real time, and a
mailbox that syncs would age the frozen data of the Outlook guests.

**The guard prompt here.** This VM does not have the policy that answers it, so Defender's signatures have to be of today.
Signs of it: a run that refuses because the baseline census ran out of its 300 seconds after a few folders, a COM read that
hangs, several "Microsoft Outlook" dialogs on top of each other. `Testbed/host/Invoke-ExchangeSignIn.ps1 -Mode Preflight`
brings the signatures up to date and waits for Security Center before every run. Outlook started within about 80 seconds
after a boot can prompt even then, so the runner starts it no sooner than 240 seconds after the boot. Answer a prompt that
stands with Deny.

**An Exchange store's row in the index** is tied to the mailbox by its name and its hash together, as any other store's.
Outlook hashes the profile's `PR_MAPPING_SIGNATURE` for it. `outlook_health` then says `matchedBy=nameAndHash`, and
`T2/LiveExchangeStoreHashTests` holds the hub to that.

### 4.4a The Exchange VM: its network, its second entry, Office's licence, and what was measured there

**Both accounts are disconnected and nothing asks for a sign-in: look at the network first.** After a restart of the host,
Hyper-V's Default Switch has another range of addresses, and the VM wakes with its old one. Outlook then reads
`ExchangeConnectionMode` 400, where 700 is connected. `ipconfig /renew` gets no answer. `Restart-NetAdapter -Name Ethernet`
on the guest, over PowerShell Direct, gives a new address in seconds, and cuts nothing off: PowerShell Direct does not use
that network. `Invoke-ExchangeSignIn.ps1` does this itself in every mode, and ends with `NO NETWORK` when it does not help.

**A sign-in has lapsed**: a token inside an older checkpoint may have. `-Mode Preflight` says `NOT-SIGNED-IN`, and
`-Mode Reauth` answers the sign-in page that Outlook then raises.

**A mailbox stays disconnected after a restore: its `.ost` is older than the server's mailbox.** `-Mode Preflight` says
`OLD-OST`, and Outlook raises no sign-in page for it, so `-Mode Reauth` has nothing to answer. The runner's `-Checkpoint`
sets both `.ost` files aside; by hand it is
`Testbed/guest/Reset-OutlookOfflineStore.ps1 -Execute -ResetSearchIndex` with Outlook closed. The index has to be made anew
with them: otherwise Windows Search keeps the old files' roots beside the new ones, two for each mailbox, and the index
tests find no store they can name.

**The test mailbox stands in the profile twice, and that is right.** Exchange adds it a second time, as an online entry with
the account's display name, because the real mailbox has Full Access to it.

* Both entries are one mailbox: the same `PR_STORE_RECORD_KEY` and the same mailbox in the StoreID. The product lists and
  searches them once, and this is the one place where that is seen on a real mailbox.
* Nothing is written through the online entry, and the settings do not name it: a count of it would take the hub's own
  changes for a loss. `T2/LiveMailboxIdentity.cs` refuses a tier in which it is watched or a bystander, or in which two
  watched stores are one mailbox.
* **On a new machine the online entry comes first, and Outlook then takes it for the account's own mailbox**:
  `Account.DeliveryStore` gives type 1, not cached, and the sign-in check says `NOT-SIGNED-IN`. A restart does not change
  it. `Testbed/guest/Set-OutlookStoreOrder.ps1 -Execute`, with Outlook closed, puts it last: the order is the value
  `01023d00` of the profile section `9207f3e0a3b11019908b08002b2a56c2`, sixteen bytes a store. Outlook crashed once at a
  start before the order was right (`mso20win32client.dll`, exception `0x1e5c03c5`) and not after; whether the order caused
  it is not known.

**The VM has been saved for weeks.** Read `-Mode Preflight` before anything else. `vmadmin`'s password never expires, so
"The credential is invalid" means a second connection at the same moment, not an old password (`Testbed/README.md` section
1d).

**When Office's licence runs out.** Office is never activated here. It has days of its own, and once they are over Outlook
starts and reads but makes no item, so nothing that writes can be tested (`Testbed/MEDIA.md`, "The licence clocks": how it
shows). Three things give days:

| | What it gives | Where it stands |
| --- | --- | --- |
| Office, installed on a Windows that has never had it | 30 days from the first start of one of its programs, and three re-arms | its 30 days run: they end about 2027-01-30, 21:10 local |
| A re-arm: `C:\Program Files\Microsoft Office\Office16\OSPPREARM.EXE`, which comes with Office | 30 days from the moment it runs; days still left are lost | **all three are left** |
| A volume key | no end in days | the maintainer supplies it, and nobody obtains one in any other way |

Microsoft's own numbers differ: 25 days before Office begins to ask, and five re-arms where no KMS host was ever met
([re-arm](https://learn.microsoft.com/en-us/office/volume-license-activation/rearm-an-office-installation-on-an-image-when-using-kms-to-activate)).
What this Office reports is what counts.

**A re-arm**, one to four days before the days end, because what is left of them is lost:

1. Update Windows first, with the run of section 4.23. It takes the lease itself and ends with a new checkpoint. Then take the
   lease and start from that checkpoint.
2. Read the licence over PowerShell Direct with the query of `Testbed/MEDIA.md`: `LicenseStatus` 2, reason `0x4004F00C`, the
   minutes left, and the re-arms left of each of the two counts.
3. Run `OSPPREARM.EXE`, without an argument, elevated. It ends with 0 and "Microsoft Office rearm successful."
4. Read the licence again: 43,200 minutes, and one re-arm fewer. No restart is needed while Office is still inside its days;
   past them, quit Outlook, restart Windows and let the runner start Outlook.
5. Take a checkpoint, `CP-13-OFFICE-REARMED` the first time, and make it the one the runner restores: the machine's
   `Checkpoint` in `Invoke-LiveTierOnGuest.ps1` and its self-test, the last of `exchangeVm.checkpoints` in
   `Testbed/testbed.json`, and the table of section 2.11. Write the new end of the days in the table above.
6. Give the lease back.

**No checkpoint keeps the days**: the licence store holds the moment they end, so a restored checkpoint has only the days that
are left today. One whose days are over makes no item until it is re-armed, if it has a re-arm left.

**After the last re-arm, build the machine anew** by `Testbed/README.md` section 1d: about an hour and a half. Windows keeps
the days and the count in its licence store on the disk, and nothing of Office is in it until an Office program first
starts; then it holds 30 days and three re-arms, together about four months. So restore `CP-02C-OFFICE-INSTALLED`, where
Office is installed and was never started, go on at E3, and give the checkpoints names of their own. Nothing is lost by it,
because both mailboxes are at Microsoft. It needs both credential files and no key. **Or use the volume key**, once the
maintainer has given it.

**The runner reads the licence on every run.** The summary's `licence` line gives the days left, the day they end and the
re-arms left. Past them - `LicenseStatus` 0 or 5, or no minutes left - the run keeps to the tests that write nothing
(`&Writes=Nothing`), and its first line says NARROWED BY OFFICE'S LICENCE. When it cannot read the licence, the filter stays
and the line says NOT READ.

**Measured there, and where it is used:**

* **The period Outlook keeps mail for** is two values in the account's own Exchange section of the profile, always written
  together: months `0x6649` (`00036649`) and days `0x665A` (`0003665a`). Outlook's slider has eleven places: 3 days (0, 3),
  1 week (0, 7), 2 weeks (0, 14), 1, 3 and 6 months, 1 year (12, 0), 2, 3 and 5 years, and All (0, 0). "Download shared
  folders" is bit `0x800` of `0x6601`. Written while Outlook runs, a pair stands after Outlook's restart. The runner writes
  All for the length of a run (section 4.23), `Testbed/guest/Measure-OfflineWindow.ps1` reads and writes the pair, and
  OutlookAI Settings writes both values.
* **Signatures of Outlook on the web come to Office LTSC 2024 too**, as `<name> (<address>).htm` within minutes, unless the
  policies for Office's connected experiences are set (`disconnectedstate`, `usercontentdisabled`,
  `downloadcontentdisabled`, `controllerconnectedservicesenabled`, each 2, under the user's
  `Software\Policies\Microsoft\office\16.0\common\privacy`). The testbed sets them. Where they are not set, a signature a
  test made would go to the mailbox, and no sweep would take it away. So no test that writes signatures runs here
  (`Requires!=LocalSignatures`).
* **An Exchange folder's index row does not carry the folder's id.** It has the node id of the `.ost` file, which changes
  when that file is made anew.
* **A folder's table gives a short id of 24 bytes for an item, and the item itself a long one of 70.** Compare long ids with
  long ids.
* **`Delete()` on the object that `Move` returns leaves the item in Deleted Items.** Open the item afresh from that folder
  and delete that one: it goes at once. The sweep of a live run does so (`LiveOutlookTestMailer.PurgeLedgerItem`) and then
  looks whether the item still opens.
* **Never ask Outlook's own store object for all its properties.** `IMAPIProp::GetProps` without a list, from another
  process, on what `Store.MAPIOBJECT` gives, ended `OUTLOOK.EXE` each time (a null read, called from `OLMAPI32.DLL`; the
  caller gets `0x800706BE`). A MAPI session of the process's own answers the same question in a tenth of a second. Nothing
  here uses `MAPIOBJECT`.
* **Mail a test sends itself can take more than three minutes to arrive.** The wait (`T2/LiveInboxArrival.cs`) says after
  180 seconds in which folder the mail is, and goes on for ten minutes. It never asks Outlook to deliver: that request is
  for every account of the profile, and would send what the real mailbox still has in its Outbox.

### 4.5 The frozen clocks of the Outlook guests

**Time synchronisation is off on both Outlook guests and their clones, and every run starts from a checkpoint whose clock
stands just after the guest's test data was built.** So the data never ages: every run finds the hub, the bystander and the
corpus exactly as old as the first one did. Never the build VM, whose runner needs the host's clock within 2 seconds, and
never `OutlookAI-Exchange`, whose sign-in at Microsoft needs the real time.

`Testbed/testbed.json`, `frozenClocks`, records both:

| Guest | Checkpoint | Frozen instant | The hub's anchor |
| --- | --- | --- | --- |
| `OutlookAI-Indexed` | `CP-24C-FROZEN-CLOCK` | 2026-10-03T17:48:32Z | 17:26:22Z |
| `OutlookAI-Unindexed` | `CP-18B-FROZEN-CLOCK` | 2026-10-03T14:55:50Z | 14:37:29Z |

**How long a run may take.** The suite starts within 45 minutes of the instant, and `T1/FrozenGuestClockTests` proves from
these records, with the tier's own code, that every check of a date holds for 90 minutes after it. The tightest is the hub's
age (section 3b): at the end of those 90 minutes the indexed hub's newest mail is 113.2 minutes old, where 115 is the limit,
and the unindexed hub's about 109.

**What breaks it, and how you see it:**

| What happened | What it does | What catches it |
| --- | --- | --- |
| A restart or a cold boot of the guest | The clock comes back at the host's time, or days beside it | `Set-GuestClockFrozen.ps1 -Verify` says `CLOCK-MOVED`. `Restart-Guest.ps1` refuses a frozen guest |
| Time synchronisation turned on | The clock jumps to the real date within seconds | `-Verify` says `NOT-FROZEN` |
| Windows' own hourly check of the clock | The clock jumps to the real date 38 to 54 minutes after the restore | The runner turns the check off after every restore (section 4.5c) |

Signs of a moved clock in a run: the frontier test calls the hub stale, a corpus window is empty, a wait ends long before
its time, or PowerShell Direct says "The credential is invalid". The repair is always the same: restore the frozen
checkpoint and stage again. Never turn time synchronisation back on, and never restart or cold-boot a guest in a run.

**`-Verify` is the guard every run passes twice**, before it prepares the guest and again right before its suite: time
synchronisation off, the guest restored from the recorded checkpoint, and its clock no more than 2 minutes before the instant
and no more than 45 after it. The runner does the rest in the order of `Testbed/README.md` section 4c.

**Work on a frozen guest outside a run** may need a restart. `Restart-Guest.ps1 -Refreeze` carries the guest's own time
across it, by setting the clock after the boot: the boot itself came back seven days away from the guest's time, 50 hours
behind the host.

**A certificate younger than the guest's clock does not matter to the add-in**: every test build is signed with one made at
that moment, so "not yet valid" there, and the VSTO runtime loads it without a question, because it trusts an add-in by its
place and its public key (section 4.8). Source files dated after the guest's clock build as any others. Not measured: an
installer that Windows itself checks, signed with a certificate that begins after the frozen date.

**Making a new frozen checkpoint**, after any change to a frozen guest:

1. Take the lease, restore the frozen checkpoint, and turn the hourly check off at once
   (`Testbed/guest/Set-GuestClockHold.ps1 -Execute`), or the clock jumps after an hour.
2. Do the work. If it needs a restart, `Restart-Guest.ps1 -Refreeze`.
3. Build the hub anew when the work took more than a minute or two on the indexed guest: it has 1.8 minutes to spare.
   `Reset-HubPopulation.ps1 -Execute`, section 3b.
4. Close Outlook with `Restart-Guest.ps1 -Refreeze`, run `Set-GuestClockHold.ps1 -Execute` again, and take an ordinary
   checkpoint of the running VM. With the check off in the checkpoint itself, the runner's own call finds it done. Copy the
   manifests off the guest now, when one is new (`Testbed/host/Copy-FromGuest.ps1`): the next step leaves it saved.
5. `Testbed/host/Set-GuestClockFrozen.ps1 -VMName <guest> -FromCheckpoint <that one> -NewCheckpoint <name> -Execute`. It
   wants the lease of step 1, restores the ordinary one, holds the clock against the host's for 20 seconds, takes the new
   checkpoint, restores it once more as the proof, and prints the values for the record. Then give the lease back.
6. Record it in `frozenClocks`, with the hub's anchor, shape key and manifest hash when the hub is new.
   `T1/FrozenGuestClockTests` then proves the instant. With a new hub on the unindexed guest, take the entry of
   `otherCheckpoints` out until section 4.7a has made that state again. Name the checkpoint in `Invoke-LiveTierOnGuest.ps1`,
   and make the clones again from it (`New-TestbedClone.ps1`), because a clone cannot make its own.
7. Remove the old one when no branch in use names it (section 2.11).

**The next one also takes the data file `throwaway@vm.invalid` out of the tier profile** (section 4.5b).

### 4.5a The guest account's password never expires

Windows' default is 42 days. A password that expires shows as "The credential is invalid" over PowerShell Direct, and on a
frozen guest the same words mean that its clock has moved.

`Testbed/guest/Complete-FirstLogon.ps1` sets `vmadmin`'s password to never expire at the first logon and reads it back, and
`Testbed/host/New-AnswerFile.ps1` refuses an answer file whose first logon does not. On a machine where it was missed:
`Set-LocalUser -Name vmadmin -PasswordNeverExpires $true`, then a new checkpoint. Every checkpoint a runner restores has it.
`CP-01-WIN-CLEAN` and `CP-02-SDK-TEST-READY` of `OutlookAI-Build` do not: set it first when you build on from them.

### 4.5b The data file in the frozen checkpoints that nothing declares

Both frozen checkpoints, and every clone, hold a fourth or fifth store in the tier profile: `throwaway@vm.invalid`, in
`C:\OutlookAI-Tier\Throwaway`. It has Deleted Items alone and no items, no account delivers into it, and no settings file
names it, so neither the count tripwire nor the sweep looks at it, and no run fails on it. It shows in `outlook_health`'s
list of stores the index holds nothing for.

It goes with the next new frozen checkpoint, and is no reason to make one. Use the detach step of `git show
5027bc1^:Testbed/guest/Reset-ThrowawayStore.ps1`: `Test-ThrowawayFile` and `Select-ThrowawayStore` with their self-test, and
the part that binds Outlook, refuses any profile but the tier's and calls `RemoveStore`. Run it NOT elevated with Outlook on
the tier profile. It is done when `outlook_health` lists no `throwaway@vm.invalid` any more. A guest built from nothing
never has it.

### 4.5c Windows' hourly look at the hardware clock

**With time synchronisation off and no time service running, Windows still compares its clock with the hardware clock about
once an hour, from an hour after the boot, and corrects any gap of more than a minute.** A VM's hardware clock follows the
host's time, and a restore does not take it back. So without a remedy every restore meets that check within the hour, and the
guest jumps to the real date: 38 to 54 minutes after it with the checkpoints in use, and with another as its guest had run
for longer or shorter. The System log calls it "System time synchronized with the hardware clock", from process 4.

**The remedy is one call**: `SetSystemTimeAdjustment(increment, FALSE)`, periodic adjustment at the normal rate. In that
mode Windows leaves the clock alone. It lives in kernel memory, so a restore undoes it.
`Testbed/guest/Set-GuestClockHold.ps1 -Execute` makes it and reads it back, and the runner calls that right after every
restore of a frozen checkpoint. When the check is not off, the run stops as not tested, exit 3. `summary.json`'s `clockHold`
has the state.

The guest scripts wait on a stopwatch and not on the clock, so a jump does not end a wait early.

### 4.6 Crash dumps, and why no draft is composed on the object that made it

**The Outlook guests and the Exchange VM ask Windows for a full dump of every crash** of `OUTLOOK.EXE` and `WINWORD.EXE`, in
`C:\OutlookAI-Q5\crash-dumps`. Some crashes leave none (section 4.15), so the run also fetches the crash events and the files
of Windows' own reports. `Testbed/guest/Set-OutlookCrashDumps.ps1` sets Windows Error Reporting's `LocalDumps` for
that, with no program added, and lets every signed-in user write there, because Outlook runs NOT elevated. The runner sets
it after every restore, fetches each dump into the run's `dumps\<guest>\`, counts a dump of Outlook as a crash even when its
event was missed (one of Word is kept and not counted), keeps the first dump of each crash and the reading of every one, and
puts the reading in `summary.txt`.
`-ProveCrashDumps` proves on the guest that a dump is written. A dump of Outlook is about 1 GB.

**Reading one: `Testbed/host/Read-CrashDump.ps1`.** It reads the minidump itself and unwinds the thread that failed with
Windows' `dbghelp.dll`. A frame has a function's name when the module exports it, and otherwise the module and an offset:
Microsoft publishes no symbols for Office LTSC. The same module and offset is the same crash.

**Crashes that are known, by where they strike:**

| Where | What it was | What holds it off |
| --- | --- | --- |
| `OLMAPI32.DLL+0x2E411`, reading address 0 | Closing a hidden inspector that was opened on the very object `Items.Add`, `Reply`, `ReplyAll` or `Forward` returned. About one new draft in 40 | The draft tools save that object, open the draft again by its EntryID and compose on that one (`ComposeReopened`). `T1/ComposeOnReopenedDraftTests` holds the code to it |
| `mso40uiwin32client.dll` | A draft opened and closed again while Outlook still works on the window of the one before | Section 4.15 |
| `ntdll.dll` or `OLMAPI32.DLL` at other places, some time after the cause | A damaged heap: an object of Outlook's was released by the garbage collector | `T1/ComChildObjectReleaseTests` (section 4.1) |
| `OUTLOOK.EXE+0x1504005`, reading address 0 | An attachment path that begins with `\\?\` | `DraftAttachments` refuses it (section 4.11) |
| `OUTLOOK.EXE`, called from `OLMAPI32.DLL` | `GetProps` for all properties on Outlook's own store object | Section 4.4a |

**What a crash looks like from a test**: "The RPC server is unavailable" (`0x800706BA`) in the test it struck and in every
test after it that needs the same Outlook. Read the first of them.

**What the remedy of the first row rests on**: an inspector on an item that was opened by its EntryID never crashed, in
thousands of drafts, and whatever was done in the inspector on the creator's object did not matter. Outlook puts an
account's default signature in only on the creator's object, so the tools put it in themselves, from the settings of the
profile Outlook runs on. And Word's editor comes straight from the hidden inspector of the reopened draft once Outlook has
loaded Word. When that is refused, the hidden window is activated for a moment and hidden again (`ComposeSurface`).

### 4.7 The pools: clones of the test machines

`Testbed/host/TestbedPool.ps1` lists the pools, `Testbed/host/New-TestbedClone.ps1` makes the clones, `vmPools` in
`Testbed/testbed.json` records them, and `Testbed/README.md` sections 1c, 4a and 4c use them. A clone is a whole copy of its
source at the checkpoint the runner restores, under the same checkpoint name.

* **It keeps its source's computer name**, its account and password, its stores and its mail server. None of it meets
  another machine, because these VMs have no network, and PowerShell Direct finds a VM by its Hyper-V name. So the one guest
  credential serves every clone, and the opt-in of a live run is the source's computer name. Another name would need a
  restart, which a frozen guest may never have.
* **A clone of a frozen guest stands at the same instant**, with time synchronisation off, and `-Verify` checks it against
  its source's record. It cannot make a frozen checkpoint of its own.
* **Licences**: it is one more unactivated Windows, and one more Office inside its days, because the clock stands still
  there.
* **Disk**: a build clone takes about 27 GB at rest, the indexed one 40 and the unindexed one 27, and the export as much
  again until it is deleted. Memory: none while it is saved.
* **`OutlookAI-Exchange` is never cloned**: it holds a real sign-in. The script refuses it by name.
* **Prove a new clone** with a run that names it (`-VMName`). `New-TestbedClone.ps1` and the runner take only a name that is
  in its pool, in `Testbed/host/TestbedPool.ps1` and in `vmPools` of `testbed.json`, behind the source. So put it there first,
  and give that change to others when the clone is proven.

### 4.7a The Office LTSC 2021 state, `CP-18B-OFFICE2021` on `OutlookAI-Unindexed3`

Two versions of Outlook are in use, and what differs between them can only be measured on both. So one clone holds a second
frozen checkpoint: the unindexed guest as it is, with Office LTSC 2021, 16.0.14334.21116, in place of LTSC 2024. The
profiles, stores, add-in and clock stay, because the removal takes Office away and leaves the user's settings.

**How it is made**, in a few minutes, on the clone or any other unindexed guest, from its own `CP-18B-FROZEN-CLOCK`, with
the disc image of `Testbed/MEDIA.md` that holds the install files, `setup.exe` and the two configurations; from the
repository's top, in PowerShell 7:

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

**Its record** is the entry in `otherCheckpoints` of `OutlookAI-Unindexed` in `frozenClocks`: the machine, the checkpoint, its
parent, and the instant read right before it, as `frozenUnix` and as `frozenUtc`. On a guest built anew it goes back in with
these new values. It stands some minutes later than the usual one, beside the same hub, so its date checks hold for less time:
`checksHoldForMinutes` plus the hub's age at its instant has to stay under 115. In the state in use it stands 8 minutes later,
and its checks are proven for 85 minutes and not for 90. `T1/FrozenGuestClockTests` proves it with the others, and
`Set-GuestClockFrozen.ps1 -Verify -Checkpoint CP-18B-OFFICE2021` holds a run to it.

**A run on it** names the machine and the checkpoint, and leaves the clone on its usual one:

    pwsh -File Testbed/host/Invoke-LiveTierOnGuest.ps1 -VMName OutlookAI-Unindexed3 <commit> -Checkpoint CP-18B-OFFICE2021

A guest can also be built with LTSC 2021 from the start, with the other disc image in step 4 of `Testbed/README.md`
section 1. That is a whole guest more; the switch above costs minutes, and leaves the two versions on the same mail.

### 4.8 What Windows and the VSTO runtime trust, for the leaked certificate

The certificate that signed v1.0.0.1 to v2.3.1.111 (SHA-1 `E205060633DD7062D4F90033130542948A69D068`) is public with its
private key, and the installer removes it. What that rests on, measured on a test guest with a certificate made for it:

* **Every removal from the user's Root store puts a question to the user**, "Root Certificate Store", with No as its
  default, also when `certutil` starts hidden. Nothing times out: `certutil` waits for the answer. No gives `0x800704C7`. So
  a silent run leaves the certificate alone, and an interactive one says first why Windows asks
  (`RemoveCompromisedCertificateFromUserRoot` in `Installer.iss`). Adding one asks as well.
* **Deleting its registry key instead asks nothing, and is worse.** Windows keeps the roots the user confirmed in
  `ProtectedRoots`, and only a confirmed removal takes the certificate off that list. After the registry route any program
  that writes the key back makes the certificate trusted again without a question; after a confirmed removal Windows takes
  such a key out within seconds.
* **A VSTO trust entry is a place and a public key**, under `HKCU\Software\Microsoft\VSTO\Security\Inclusion`. The runtime
  then loads any add-in at that place whose manifest that key signed, and reads neither the certificate's name nor its dates
  nor its chain. So an entry for a leaked key lets whoever can write in that folder run code in Outlook. The installer
  removes every entry whose key has the leaked modulus, however the XML around it is spelled
  (`RemoveCompromisedTrustEntries`; `T1/InstallerCompromisedTrustEntryTests`). The lists are per user, and there is none for
  the whole machine.

### 4.9 Folder ids on an Exchange mailbox

Measured on the Exchange VM, whose profile shows the test mailbox twice (section 4.4a). The product's code for folders and
stores by id rests on it:

* **Both entries of one mailbox have the same StoreID**, byte for byte, and their top folders have one provider UID. A
  folder id of the online entry always opens in the cached one. So one mailbox is listed and resolved once.
* **Outlook opens an id that no folder has.** `GetFolderFromID` answers with a folder without a name, a parent and a record
  key. So a folder without a record key is no folder. While Outlook is not connected the same id is refused, after up to 26
  seconds.
* **Reading a store's top folder costs 2 to 4 ms**, also in an Outlook that has just started and also with the network cut,
  because Outlook answers from what it holds. Of a mailbox that Outlook does not cache the first read costs a quarter of a
  second, once for each start of Outlook. Not measured: that first read while the server cannot be reached. For that the
  product does not read the top folder of such a store while Outlook says it is offline.
* **An appointment has no `ReceivedTime`.** The index gives its creation time as the received date, and a yearly holiday
  comes back once for each year, made tenths of a second apart. So an item without a received time is matched on its
  creation time, the nearest one.

### 4.10 Waiting runs ask Hyper-V nothing

`Get-VM` and its like run inside Hyper-V's service, and a read of `Win32_OperatingSystem` takes over a second of a processor
in the WMI service. Eighteen runs that each asked every few seconds made the PC slow: about half a processor for each run
that waited. So a run that waits holds a ticket in `%SystemDrive%\OutlookAI-Testbed\queue\`, tells a free VM from its lock
and lease files, and sleeps until one of those files changes or 30 seconds have passed. That costs nothing that can be
measured. A run that has a VM reads its state with one narrow query by its id. `Testbed/host/TestbedPool.ps1` has it, and
its head says how.

Save a running VM before you restore a checkpoint over it: a restore over a running guest left it out of PowerShell Direct's
reach for six minutes.

### 4.11 Paths that crash Outlook when they are attached

What `Attachments.Add` of Outlook 2024 does with a path, and why the draft tools refuse some of them
(`McpServer/OutlookAI.Core/Services/DraftAttachments.cs`; `McpServer/README.md` has the rules):

| The path | What Outlook does |
| --- | --- |
| anything that begins with `\\?\`, whatever the file is called | **crashes**, every time, at `OUTLOOK.EXE+0x1504005` |
| an alternate data stream, `file.txt:stream` | refuses it, `0x80070002` |
| a file called `CON.txt` by its ordinary path | refuses it, `0x80070057` |
| a path of more than 259 characters | refuses it, `0x80070003` |
| an ordinary file through `\\.\C:\...` or `\??\C:\...` | attaches it |

`T2/LiveDraftAttachmentPathTests` holds the real Outlook to it, with refusals only, and `T1/DraftAttachmentsTests` every
spelling.

### 4.12 A new .NET SDK on the test machines

Nothing that targets a new .NET can be tested before the checkpoints the runners restore hold its SDK. `Testbed/MEDIA.md`,
"The .NET SDK", has the installer and its hash, and `Testbed/media/media.json` its entry, which changes first.

**The build VMs**: steps B3 and B4 of `Testbed/README.md` section 1c from the present base, one member after the other, or
the first one and then new clones of it. Hold the runner's lock and the lease. Give the installer in as a disc image: 20
seconds where PowerShell Direct takes three minutes. Hyper-V takes some seconds to let go of a disc, so wait until the drive
reads empty before the checkpoint.

**The frozen guests**: by section 4.5, "Making a new frozen checkpoint". Every second before the ordinary checkpoint moves
the frozen instant, and the installer alone takes three and a half minutes, so build the hub anew in the same go: the indexed
one has 1.8 minutes to spare.

**The Exchange VM**: a run that starts from a checkpoint installs the SDK itself when it is missing. Take a new checkpoint
after it (`-GreenCheckpoint`).

**Both SDKs side by side.** A newer SDK builds an older target only with that target's packs: for .NET 10 offline SDK
11.0.100 needs version 10.0.15 of `Microsoft.NETCore.App.Ref`, its `Host.win-x64`, `Microsoft.WindowsDesktop.App.Ref` and
`Microsoft.AspNetCore.App.Ref`, which SDK 10.0.404 brings and 10.0.401 does not.

**The mail server's own runtime** is another thing: setup's helper puts a private copy of Microsoft's .NET 11 runtime in
`%LOCALAPPDATA%\OutlookAI\dotnet`, and `McpServer/README.md` has how. What was seen on a guest without a machine-wide .NET
11: a fresh install and a silent update both end with a server that answers on that copy, without administrator rights and
with nothing written for the whole machine. After an uninstall two things stay that are not OutlookAI's to remove: Inno's
`is-*-uninstall.tmp` folder, which its next run clears, and on a test machine the test build's certificate in the user's
TrustedPublisher store. An installer that asks something, started where nobody can answer, waits for ever: run it `/SILENT`.

### 4.13 The load limit and the pause switch: the measurements

`Testbed/README.md` section 5b has the rules; `Testbed/host/TestbedLoad.ps1` is the gate every run passes, and
`Testbed/host/Set-TestbedPause.ps1` the switch. Measured on the testbed host, 32 logical processors and 128 GB:

**What counts as busy.** Windows' counter `\Processor Information(_Total)\% Priority Time`: the share of time the processors
ran threads that are not low priority. The line is between 7 and 8, so a process below normal priority or idle does not
count and a normal one does:

| A busy thread of | its priority | `% Priority Time` of its processor |
| --- | --- | --- |
| an idle process | 4 | as without it |
| a process below normal | 6 | as without it |
| a normal process, its thread below normal | 7 | as without it |
| a normal process | 8 | 100 % |

* Windows takes a processor away from low-priority work as soon as something else wants it, so that work does not slow the
  maintainer's programs.
* Adding up the processes' own times instead does not work: in 30 seconds over a thousand short programs had ended, and a
  fifth of the busy time belonged to no process on either list.
* `% Processor Time` beside it is busy in all. Task Manager shows `% Processor Utility`, 13 to 19 points higher.

**Why 30 seconds.** A look over 10 seconds swings by 40 points within a minute and lets a run in on any dip. One over 60 is
steadier and costs every run a minute.

**Why the starts of other runs count.** A new run's load shows only once its VM works. Every run that waited sees the same
dip, so the VMs others took in the last 120 seconds count on top, at their share of the host: 12.5 % for a build VM, 18.75 %
for an Outlook guest.

**Why a budget of half the processors, and not Hyper-V's own limits.** On client Windows, Windows itself schedules the VMs,
and then Hyper-V's caps and weights are not enforced: a cap of 25 % changed nothing. A busy VM's threads move between
priority 15, above every program, and 1, below all of them, about half the time each, and nobody can lower them: Windows
accepts another class for the VM's processes and nothing changes. So the budget bounds how many run. With up to 14
processors of test VMs at work on a full host, each of four busy normal threads still got 92 to 99 % of a processor, and was
never stopped for longer than 30 ms. The share is `$TestbedVmProcessorShare`. Not measured: four test VMs at work with all
their processors, and a program of the maintainer's that wants more than 16.

**Why half of a VM's work is not counted by the limit**: for that half it gives way to every other program. The budget
counts the VM at its full size.

**Memory**: a build VM holds its fixed 6 GB, the Exchange VM its 8, and an Outlook guest resumes at 2.5 and grows to 4 to 5
GB in a run, counted as 6.

**What an agent starts runs below normal priority**, and that is the right level. The same build took 12 to 28 seconds at
normal, 20 to 55 below normal, and 31 to 396 when idle, because idle work gets only what all the other low-priority work
leaves. Windows' efficiency mode is not passed on to child programs. The C# compiler server always starts at normal
priority, so `McpServer/Directory.Build.props` builds without it outside Visual Studio; that costs a build about half as
much time again.

**Builds of live runs on the host need not be kept apart.** Six at once took 8 to 11 minutes each, one alone on the same
full host up to 10.5. One after another, the last of six would have waited half an hour.

### 4.14 Signature settings an administrator makes

OutlookAI follows Outlook where an administrator names a default signature. What Outlook does was measured with the setting
in place before Outlook started, because Outlook reads it then, and one call repeats it on an Outlook guest:

    pwsh -File Testbed/host/Invoke-LiveTierOnGuest.ps1 -Kind Unindexed <commit> -SignatureSettings GroupPolicy [-SignatureValueKind String] [-SignatureDialog]

| Scenario | Under `HKCU\Software\`, `NewSignature` and `ReplySignature` in | The hub's own defaults |
| --- | --- | --- |
| `GroupPolicy` | `Policies\Microsoft\Office\16.0\Common\MailSettings` | replies only |
| `Preference` | `Microsoft\Office\16.0\Common\MailSettings`, a deployed default | new mail only |
| `PreferenceNoOwnNew` | the same | replies only |
| `NoSetting`, the control | nothing | both |

`Testbed/guest/Set-SignatureSettings.ps1` sets it up with administrator rights while Outlook is closed, the checkpoint
undoes it, and the run is narrowed to `T2/LiveSignatureSettingsTests`. `-SignatureDialog` runs the test of Outlook's own
Signatures dialog alone. The two stay apart, because opening the dialog changes what the other one reads.

**What Outlook LTSC 2024 does, for a policy and for a deployed default alike:**

* **An account's own default goes into a mail, whatever the setting names**, and where the account has none, nothing goes
  in: for a new mail, a reply and a forward.
* **The Signature button of a mail stays open**: one message may get another signature, or none.
* **Outlook's Signatures dialog lets nobody change anything**: its boxes, its list and its New, Delete, Save and Rename
  buttons are shut. Without a setting they open within 3 seconds.
* **Opening that dialog writes the setting's names over every account's own defaults**, with nothing pressed. From then on
  the first line above gives the setting's signature.
* **Word's `EmailSignature` reports no default at all**, so it is no way to read what Outlook puts in.

So a draft gets the account's own default, and `manage_signature` refuses every change while a setting names a default
(`SignaturePolicy`; `McpServer/README.md` has the rule). Not measured: Cloud Policy, which writes the same values in a key
of its own and is treated as Group Policy; `DisableSignatures`, taken to mean no signature; a setting that names one of the
two alone.

### 4.15 The crashes of Outlook around drafts

What is known of each, so that a new crash is recognised and a new test does not bring an old one back. Section 4.6 has the
table by module and offset, and how to read a dump.

**A reply made in a window that was once drawn with a picture in it.** It crashes Outlook LTSC 2021 and 2024, mostly at
`mso40uiwin32client.dll+0x11D8C7` or `+0x11DA7E`, writing near address 0x40000, and elsewhere as `OUTLOOK.EXE+0x709BCB` or
in `mso.dll`.

* *What happens.* Outlook opens every mail that nobody sees in one hidden compose window, makes its replies and forwards
  there too, and takes a new window after 66 mails. When that window is drawn while it holds a mail with a picture, Word
  keeps a list of what it drew, and the list still names the background of that page after the mail is closed. `Reply()`,
  `ReplyAll()` and `Forward()` have Word draw by it, so it writes into memory that is another object's by then.
* *What brings it on.* A draft that somebody else opens again between two calls of the draft tools. With its window
  activated Outlook crashed after 46 to 290 drafts. With the editor only read, and a signature on the drafts, it crashed in
  every one of ten runs, after 22 to 271 calls, inside the next `update_draft`. The draft tools by themselves, their drafts
  shown or not, a person typing beside them or not, crashed nothing in over 20,000 calls. With page heap on (below), a draft
  with a picture that was changed twice and then a reply stopped Outlook all the same.
* *What the product does.* `KeptComposeWindow.Renew` opens and closes two empty mails before every reply and forward, so
  Outlook takes a new window. It costs 0.10 to 0.17 seconds.
* *What the tests do.* A test opens a draft itself only after the product's last call on it, reads the editor directly and
  never activates the window (`LiveOutlookTestMailer.ReadDraftLook`). `T1/DraftReadPromotionTests` names the few that may
  activate one, and why. A test that looks into a signed draft's window through Word gives the next one another Outlook.
* *Why it can leave no dump.* The fault lies inside a call from Windows' kernel, and then Windows reports it with event 1000
  as `0xC0000005` and writes no local dump. The runner keeps event 1001 and the files of the report folder in `wer\<guest>\`
  for it. A crash at one of these two offsets without a dump is this one.
* *Not known*: that the crashes of LTSC 2024 at the first two offsets have this cause. The address and the need for a shown
  window and a signature fit; their dumps were not read for it.

**Outlook crashes as it ends**, at `combase.dll+0x19DA08`, after two mails that each held an Office object and a chart.
Outlook counts its open windows, often counts such a mail's window off twice as it closes, and then shuts Visual Basic while
Word still holds a pointer into it. It needs a document that was given out through `WordEditor` in the window Outlook keeps,
which both the mail server and the pane do. Nothing is lost: the last window has closed by then. So OutlookAI leaves it
alone, because keeping it away would hold Outlook up for 0.15 seconds after every mail. The live tests put an Office object
and a chart into a mail each (`OpenDraftDocument.PutIn`), and keep doing so, or the run ends with a crash.

**Outlook crashes in Office's own `chart.dll`** while a chart is put into a mail, or after a draft with a chart just made is
closed without saving and Excel still talks to it. Seen at `+0x13DC4A`, `+0x3B757` and `+0x1313FA`, with no line of
OutlookAI on the stack. A test that makes charts one after the other leaves some seconds between them and closes the chart's
sheet as a person would.

**Finding the cause of such a crash.** A wild write shows long after it was made. Page heap has Windows give every block of
memory a page of its own, so that Outlook stops at the faulty access itself: `GlobalFlag` 0x02000000 and `PageHeapFlags` 3
under `HKLM\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Image File Execution Options\OUTLOOK.EXE`, on a test guest, before
Outlook starts. The crash above then came in three of three runs, where it came once in a whole tier without. The guest's
checkpoint takes it away again.

### 4.16 Where the test machines' files are on the host

Each VM has a folder of its own, `<the testbed's project folder>\<VM>\`, with `Virtual Machines`, `Snapshots` and `Virtual
Hard Disks` in it. A VM that `New-TestbedVm.ps1` made has its `<VM>.spec.json` beside them, by which that script and
`Set-GuestClockFrozen.ps1` know it again; a clone has none, and stands in `vmPools` of `testbed.json`.
`Testbed/host/New-TestbedVm.ps1` and `New-TestbedClone.ps1` take the project folder from the machines that exist and never
ask the host for its default folders; a PC with no test machine yet gives it with `-ProjectPath`.

`Move-VMStorage` moves a machine, with administrator rights and under its lease. It sets the creation time of every
checkpoint to the moment of the move. Nothing rests on that: the frozen instants are in `Testbed/testbed.json`.

### 4.17 Where the windows of drafts open

**No window of Outlook's that has a taskbar button may stand off the screen, not even for a moment**: the user clicks the
button and nothing shows. `OpenedWindows` and `WindowPlaces` in `McpServer/OutlookAI.Core/Com/` hold to it. What they rest
on, measured on LTSC 2024:

* **Outlook keeps the window of a closed mail, hidden, and opens the next mail in it, where it stands.** So a window that
  was moved off the screen comes back there with the next mail, a person's own too. Releases up to 3.1.0.325 moved them, so
  a window can still stand there, or on a monitor that was unplugged. Every window OutlookAI opens first has each of
  Outlook's windows brought back that stands on no monitor.
* **Closing a window that was never shown stores its place** in `HKCU\Software\Microsoft\Office\16.0\Outlook\Message`,
  `Frame`, as the place of the next new one.
* **No key brings such a window back**: the taskbar button, Windows + Left and Windows + Shift + Left did not, on one
  monitor. Only Move on the window's own menu does.
* **An Outlook without a main window ends when its last mail closes**, though OutlookAI holds it. So an update never closes
  an open draft's window (section 4.22).

`T2/LiveDraftWindowPlaceTests` holds Outlook to it: it moves windows off the screen itself, as an old release left them, and
fails on any that shows on no monitor, also for a moment. Not measured: more than one monitor, and a scaled screen.

### 4.18 What Outlook keeps of every draft

Outlook's own handles grow with every draft and come back when it ends. OutlookAI does not cause it: the same calls made by
other code, without the add-in, leave the same. So nothing was changed, and a run that shows it has found nothing new.

| The call | Windows events that stay |
| --- | --- |
| `Reply()` or `Forward()` | 4 |
| a compose window opened and closed | 4, and 8 when Word was loaded into it with a form page |
| `reply_draft`, `replyall_draft`, `forward_draft` | 12, and 13 with a signature |
| `new_draft`, `update_draft` | 8 |
| `thread` | 1 |
| every other tool | under 0.5 |

* **What holds them** is a list in `OLMAPI32.DLL`, Outlook's own MAPI, that keeps each object that was closed.
* **What it costs**: a draft takes about 10 ms longer for every 1,000 handles, so some 4,500 drafts in one Outlook before it
  takes half a second more.
* **A shown draft with the pane** leaves about 2 of Windows' GDI objects, and a new chart or Office object some 8, of the
  10,000 a program may have.
* **Memory levels off**: after 240 changes of one draft Outlook held no more than before, with Office objects in it or
  without.

Windows' report `RADAR_PRE_LEAK_64` about `OUTLOOK.EXE` comes at set moments of Windows' own timer. It names no test and was
no sign of a leak.

### 4.19 The released version updating itself to a release candidate

**Every installed copy reaches a release through its own updater, and that updater is the last release's.** No test of
today's code runs it. So before a release one call shows the whole way on an unindexed Outlook guest:

    pwsh -File Tools/Publish-Release.ps1 -VersionBump X.Y.Z          # the dry run: builds and signs the candidate
    pwsh -File Tools/Publish-Release.ps1 -VersionBump <a higher one>  # the same commit once more, as the version after it
    pwsh -File Testbed/host/Invoke-ReleaseRehearsal.ps1 -Candidate .work\release\v<version>\OutlookAI-v<version>.exe -Next .work\release\v<the one after it>\OutlookAI-v<the one after it>.exe -Execute

`-Next` is what the candidate's own updater finds, and that updater has to bring every later release to everybody who has
this one. Without `-Next` the cases `NewUpdater` and `CutOffUpdate` are left out, and the summary says so.

Exit 0 is PASS. `summary.txt` in `.work\release-rehearsals\<run>\` has every check, and each case's folder numbered pictures
of its steps. **Look at them**: a check sees only what it was written for, and a cut-off pane was found in a picture. The
candidate that a release then publishes is built again from the same commit under another signature. A release stops for no
missing or failed rehearsal: it says how the newest whole one ended, from its `summary.json`, and how many files changed since.
It says the same of the newest whole live run on each kind of guest.

**Its cases**, each on the restored guest (`-Cases` takes some of them, in the order given):

| Case | What happens | What has to hold |
|---|---|---|
| `Update` | the released version installed, started, closed; it updates itself; then the new version, its uninstall and an install after that | the table below |
| `BrokenUninstall` | after the update, an uninstall ended by force while the settings have their other name, then the candidate's setup | every setting is back under its own name |
| `FreshInstall` | the candidate double-clicked on a PC that never had OutlookAI and has no AI app, and its uninstall | Settings and the pane say what is not on this PC; the uninstall keeps the settings and takes the rest |
| `AbortedUpdate` | an update that finds a file of OutlookAI's in use, taken up again at the next Outlook start, and refused there by a mail server that runs as administrator; a setup by hand with Outlook open and such a file in use; one cancelled and one ended by force while it writes, then Outlook, which starts without OutlookAI, and the setup run again by hand; an update refused twice with nobody at the PC; an Outlook opened while OutlookAI's folder is empty; an uninstall with Outlook open, and one beside a mail server that runs as administrator | a setup that does not finish leaves the version that was there, file for file, but one ended by force, after which the next setup makes OutlookAI whole; the second refusal names what is in the way, and its message ends by itself after five minutes, after which mail works again; an Outlook opened while there is no whole OutlookAI asks nothing, and the next one has it; an uninstall leaves nothing of the program, or has Windows delete at the next sign-in what still runs, and says so |
| `RuntimeRefused` | the update while Microsoft's .NET runtime cannot be had; after that it can, and Outlook is started again | setup ends; Settings names the missing runtime; the next start brings it, and the mail server works with nobody doing anything |
| `RuntimeStalls` | the same, while the download stops half-way with its connection open, and Outlook is opened meanwhile | Outlook opens, and a new mail in it has its pane; setup ends within its own limit; once it has, that Outlook does the rest of OutlookAI's start, without being closed; then as above |
| `NewUpdater` | the candidate installed and started; it finds `-Next`, fetches it, and Outlook is closed | the update installs itself and asks nothing; the next Outlook has the later version, whole, and its mail server answers; no installer is left |
| `CutOffUpdate` | the same, but what waits for Outlook to close is ended first, as Windows does to it when a PC is shut down with Outlook open | nothing installs when Outlook closes, and the installer stays; the next start of Outlook installs it beside that Outlook, without a window and without a second download, and its pane says to restart Outlook |

**Run only when they are named:**

| Case | What happens |
|---|---|
| `PaneOnly` | the candidate installed at once, and the pane alone at every scale, in some minutes |
| `NoCertificate` | the candidate on a PC that never had OutlookAI, with its certificate taken out of the trusted publishers before Outlook first starts: Outlook asks the same question as with it, and loads the add-in once Install is chosen |
| `OpenChat` | the update while chats of Claude Code stand open, in a terminal and as its VS Code extension runs it; each is asked about mail before and after |
| `NextUpdate` | the candidate updates itself to a later version, with chats of Claude Code and Codex open: an older .NET runtime replaced, an update refused and taken up again without a second download, chats and servers that start while setup copies, two setups at once |
| `BusyPc` | the same two versions: the download on a full disk; setup over an Outlook with mails being written, a window that waits for an answer, or one that runs as administrator; setup on a full disk |
| `OtherPc` | the candidate on a PC that has .NET 11 for every user, and for a Windows user whose folder has an apostrophe in its name |

`NextUpdate` and `BusyPc` need `-Next` too:

    pwsh -File Testbed/host/Invoke-ReleaseRehearsal.ps1 -Candidate <the candidate> -Next <a later one> -Cases OpenChat,NextUpdate,BusyPc,OtherPc -LimitMinutes 160 -Execute

The chats are the real programs, never logged in and with no network. `Testbed/guest/OpenChat.cs` answers in the model's
place, and says only "call the mail tool" and what the tool answered. Codex runs with `--no-daemon`, because its background
server comes only with an installed Codex.

**What an open chat does after an update**, which is the AI app's doing:

* Claude Code as VS Code runs it reads mail at the next question. In a terminal it answers "No such tool available ... has
  disconnected" until `/mcp reconnect outlookai`.
* Codex gets "Transport closed" until a new chat is started in the same window.
* A chat that is asked or opened while setup has OutlookAI's folder empty has no mail, and does not get it later: it takes a
  new chat.

**The case `Update`, a phase at a time** (`Testbed/guest/Measure-ReleaseRehearsal.ps1`):

| Phase | What happens | What has to hold |
|---|---|---|
| Prepare | the add-in of the checkpoint taken out with every trace of it, and the .NET the new server could find machine-wide; a server on the guest that answers for GitHub and Microsoft; Claude Code and Codex, never logged in, each with another program's server; the copy of Claude Code's configuration that 3.1.0.325 makes when it changes that file | OutlookAI was never here; the clock held (4.5c) |
| Install | the installer of the latest release, as GitHub publishes it, double-clicked | that version is installed |
| FirstStart | Outlook as a person starts it, VSTO's question answered with Install; a tuning choice made | it polls, downloads the candidate and accepts it; its pane says "ready - installs on close" |
| Update | an agent's mail server connected to Outlook, then Outlook's window closed with its X | Outlook ends; setup starts by itself, asks nothing and ends; the new version, its .NET runtime and VSTO's trust are there; the program files of the version before it, the folder they waited in and the five values it noted for itself are gone; every setting is as it was; the old mail server is gone; Claude Code and Codex hold the new entry and keep what is not OutlookAI's; the copy of Claude Code's configuration is gone, or still there where Claude Code is switched off |
| SecondStart | Outlook again; the Settings button; the Updates and AI apps pages; Claude Code's switch off and on, and once with the window closed right after the click | nothing asked; the group on the Home tab; one poll, no download; the switch takes the entry out and puts it back; the new mail server answers |
| Pane | a new mail, an instruction typed, "Draft new email"; the pane dragged wider and narrower | the stand-in's answer is in the draft; the pane's parts stand inside it; Outlook ends, and no second setup starts |
| QuickPane | Outlook started and the pane asked at once, with the real Claude Code, not logged in | the request ends with its reason, to be read on screen to its last words; the start's pass over the AI apps and the request leave their settings whole |
| Scaled | the pane at 125, 150 and 200 %, asked with the real Claude Code, not logged in; then the mail's window made so low that the pane scrolls | the same as at 100 %; the error stands there to its last words, also scrolled down |
| Uninstall | the uninstaller, with RegisterAI's file held as a running program's is until it says that it waits | every setting stays but setup's own, with the audit log, signature backups and saved attachments; nothing else is left, a copy of a changed contact neither; OutlookAI's entries in the AI apps go, the others stay |
| InstallAgain | the candidate's own setup, double-clicked | the prompt and the choices from before the uninstall are in use |

**Where it differs from a person's PC**, and so what it does not prove:

* GitHub and Microsoft are a server on the guest. Four names stand in its hosts file, with a certificate that only that
  guest trusts, and the answer is GitHub's own for the latest release with the candidate's tag, name, size, notes and digest
  in it. So the installed version is unchanged and runs its own code, but proxies, GitHub's rate limit and a slow line are
  not in it.
* The clock is the frozen one (section 4.5), so the candidate's signature is read with that date. Its root is trusted on no
  machine but the maintainer's; the updater accepts exactly that result, with the pinned certificate.
* The guest is not a new Windows: the VSTO runtime and the .NET SDKs were on it before. Prepare moves its .NET 11 aside, so
  the server can only run on the runtime setup puts in `%LOCALAPPDATA%\OutlookAI\dotnet`.
* The profile holds POP accounts with data files, no Exchange.
* The guest's screen offers 100, 125 and 150 %; the run asks for 200 % as well and says that it is not to be had. It uses
  1920x1080, because on 1024x768 Outlook puts the OutlookAI group behind the "..." of its one-line ribbon.
* The pane's Claude Code is the live pane tests' stand-in, but in `QuickPane` and `Scaled`, which ask the real one. The real
  Claude Code and Codex come from `-AiApps`, by default `.work\media\ai-apps` with a copy of `claude.exe` and `codex.exe`. In
  the case `Update` they are there for their settings and for those two phases; in `OpenChat` and `NextUpdate` chats run in
  them. Without that folder the run goes without them, and says so and what it left out. No login goes into a guest.
* `-ClaudeCodeOff` is the other half of the users: those who told the released version not to register in Claude Code.

**What setup, the updater and the uninstaller rest on:**

* **An open Outlook keeps no update and no uninstall out.** Office's runtime copies an add-in's files to
  `%LOCALAPPDATA%\assembly\dl3` and Outlook runs those. They are not among the modules of its process, so a check that looks
  there finds none.
* **Windows refuses to rename a folder from which a .NET program runs**, though its single files can be renamed. So a mail
  server that setup may not stop, because the app that started it runs as administrator, keeps every update out.
* **OutlookAI's folder is not whole for 0.6 to 2.3 seconds of an update.** Only a power cut in those seconds leaves Outlook
  without OutlookAI, and setup run again by hand repairs it.
* **Inno Setup adds an update's uninstall list to the old one.** 3.1.0.325 marked the whole key `HKCU\Software\OutlookAI`
  for deletion at uninstall, and no later installer can take that back. So the uninstaller gives the settings another name
  while Inno Setup works through its list, and the next setup puts back what a broken-off uninstall left there.
* **`DelTree` looks into no folder when it may not delete files**, so the uninstaller removes the empty folders itself.
* **An Outlook that waits at VSTO's question answers UI Automation never**, so the guest script reads windows by Windows'
  own list.

**The mail server's first start after an update is Microsoft Defender's time**: it reads each file as the server loads it,
for 4 to 9 seconds of processor time where the server itself takes 0.7. Only a real start takes that away, because Defender
looks again when a program loads a file. So setup starts the new server once itself, and a chat that is opened right after
gets its answer in 0.4 to 1.8 seconds instead of 5 to 12, or 33 on a busy PC. After a restart of Windows Defender reads
everything again. Measured on a build VM with 4 processors. Compiling the server ahead (`PublishReadyToRun`) made it no
quicker. Not measured: many chats that start a server at once, Defender with new signatures, and another virus scanner.

### 4.20 How a draft leaves Outlook

What a received copy shows does not say how a mail travelled. So two test classes read each mail raw from the guest's own
mail server (`T2/SinkWatch.cs`, `T2/WireMail.cs`): `T2/LiveDraftsLeaveAsNormalMailTests` in every tier, one mail of each
kind, and the long one, `T2/LiveDraftOnTheWireTests`, when it is selected alone:

    pwsh -File Testbed/host/Invoke-LiveTierOnGuest.ps1 -Kind Indexed -FilterSuffix '&FullyQualifiedName~LiveDraftOnTheWireTests'

* **A draft to which a form page was added and that is then saved leaves as plain text with a `winmail.dat`**, 72 of 72
  times, and nothing undoes it: every recipient without Outlook loses the text's layout and the pictures. Its sign in the
  draft is `PidLidCustomFlag` (0x8542). So the product adds Outlook's "Message" page only to a draft it closes without
  saving, to load Word unseen (`ComposeSurface.LoadWordUnseen`).
* **An edit made without showing the window is kept only when the open mail itself is changed before `Close(olSave)`**
  (`DraftEdit.MarkChanged`), and the saved draft is read back (`DraftEdit.WasKept`).
* **A reply to a rich-text mail leaves with a `winmail.dat`, and a forward of one that holds a picture too**, made by hand
  or by the product, 14 of 14 each. That is Outlook's own. The test holds the product to leaving as a person's own mail
  does.
* **Outlook marks neither the quoted mail nor the signature of a plain-text draft.** So the product marks what a reply holds
  before it writes (`UnmarkedQuote`, `UnmarkedSignature`).
* **Outlook drops the marks of the sender's own signature from a reply**, 10 of 10.
* **A hidden window to which the page was added takes the keyboard** for about a second while a person types in Outlook. A
  plain read of the editor does not.

Office LTSC 2021 gave the same numbers. Not measured: an Exchange account.

### 4.21 A mailbox that is not one of the user's own accounts

What Outlook does in a shared or delegate mailbox decides what OutlookAI has to do there. No shared mailbox is needed to see
it: the Exchange VM's real mailbox has Full Access to the test account's, so in a second Outlook profile that holds the real
mailbox's account alone, the test account's mailbox opens as somebody else's. Nothing is written in the real mailbox, and no
test writes in a mailbox that is somebody else's. So the mails to answer are put there first, by a run in the profile that
holds the test account.

**The three runs**, one call each:

```
pwsh -File Testbed/host/Invoke-LiveTierOnGuest.ps1 -VMName OutlookAI-Exchange <commit> -SharedMailboxSeeds
pwsh -File Testbed/host/Invoke-LiveTierOnGuest.ps1 -VMName OutlookAI-Exchange <commit> -SharedMailboxName '<the test mailbox's display name>'
pwsh -File Testbed/host/Invoke-LiveTierOnGuest.ps1 -VMName OutlookAI-Exchange <commit> -Checkpoint <the newest checkpoint>
```

1. **The mails.** Eight tagged mails sent by the test account to itself, two left in its Inbox, one HTML and one plain text,
   and six moved to a test folder inside a test folder. They stay: `T2/LiveKeptItems` tells the end-of-run sweep so, in a
   run the host recorded in the test account and nowhere else, and the ledger hands the run's marker to the sweep of the
   next run there. So no other run may use the VM between this one and the next.
2. **The second profile.** Its display name is the one thing the command line has to give, because no tracked file may hold
   it: the first run writes it in its `live.trx`, on the line `THE NEXT RUN`. The runner then:
   * closes Outlook, restarts Windows and makes the empty profile `OutlookAI-Shared` the default one;
   * sets the data files aside and has the search index rebuilt, because a second data file of a mailbox gives its name two
     roots in the index and the tests' scope finder never picks between two;
   * answers Outlook's own account setup for the real mailbox (`Testbed/host/Invoke-ExchangeSignIn.ps1 -Mode NewProfile`),
     closes Outlook, and sets the data file aside that it made meanwhile, because that one can lack folders (below);
   * with Outlook closed, gives that account two test signatures as its defaults (`Set-SignatureSettings.ps1 -Scenario
     NoSetting`), which runs on this VM only in that profile and only while the policies are set that keep Office from
     copying signatures to the mailbox;
   * turns on OutlookAI's "Keep shared mailboxes fully cached" (`DisableSyncSliderForSharedMailbox` 1), which a refused
     search there advises. The summary's line `shared` says when, and a run in which it did not stand before Outlook's start
     ends as not tested.

   The settings are `machineProfile` `ExchangeGuest`: every write is refused in both mailboxes, and both are counted before
   and after. The run takes every `Requires=DelegateStore` test and the measurement: a new mail, a reply and a forward
   there, HTML and plain text, each window closed unsaved within seconds, because Outlook saves an open one by itself after
   three minutes. Its control is a new mail of the real mailbox's account, which must hold that account's own default. The
   VM rests on the second profile, so that the same run can be repeated after a change.
3. **The way back.** The checkpoint restores the first profile, the signature folder and Outlook's settings, and that run
   sweeps the eight mails by the first run's marker. The runner refuses an ordinary run on the second profile that names no
   checkpoint.

**What Outlook does there**, LTSC 2024. The account had one signature as its default for new mail and another for replies
and forwards:

| The window | The signature Outlook put in | Sent from | On behalf of |
|---|---|---|---|
| a new mail of the user's own account (the control) | the account's own, for new mail | the account | nobody |
| a new mail made in the other mailbox | the account's own, for new mail | Outlook names none | nobody |
| a reply and a forward there, HTML or plain text | the account's own, for replies | the account | the other mailbox |

So Outlook looks at the account and not at the mailbox. It names the account in `MailItem.SendUsingAccount` as soon as
`Reply()` or `Forward()` returns, and `OutlookComSession.SignatureAccountOf` goes by that where no account delivers to the
mailbox. The test writes what OutlookAI decides (`DECIDED`) beside what Outlook put in (`MEASURED`), and fails when they
differ.

**A folder of that mailbox can be on the server and not in Outlook at all.** The first data file of a new profile lacked 8
of the 39 folders, and the mails in them, for hours. Nothing in Outlook brought them: Send/Receive, a restart, opening the
folder by its server id, nor the setting above. A new data file did, 14 of 14 times, within 14 seconds. Likely its first
download was cut off. That is why the runner sets the first one aside. OutlookAI says so meanwhile: a search is held back
once with the server's number, then answers and says it first. A test of the shared mailbox waits two minutes for it
(`T2/LiveSharedMailboxArrival`) and then accepts either answer. `T2/LiveStaleIndexRowTests` proves nothing where the nested
folder is away, and says so.

**What counting that mailbox rests on.** `CountMailboxes` takes the folders from one table of the server and their numbers
from the copy on the PC:

* The copy opens with `MAPI_BEST_ACCESS`, and refuses who asks for reading alone (`0x80070005`).
* It does not hold every folder, and for each it lacks Outlook asks the server three times, 35 to 45 ms each, at every
  question. Asked folder by folder, two shared mailboxes take 16 to 20 seconds. With the folders from one table of the
  server it is 1 to 2 seconds on a quiet line and up to 5 on a busy one.
* A folder of the copy has to be opened by the id its parent's table gives. Opened by Outlook's own, lasting id it has the
  right number of items and a table without rows.
* The copy does not keep `PR_FOLDER_CHILD_COUNT` up to date, so that number says nothing.

Not measured: how soon a folder made on this PC in a shared mailbox is on the server, which is why the folders are compared
at every count; and two shared mailboxes side by side.

### 4.22 Drafts that are what was asked

`McpServer/README.md` says how the draft tools work. What is measured about Outlook and Word under them, on LTSC 2024 and,
where not said otherwise, on LTSC 2021:

* **Outlook's "Message" page loads Word unseen**, on a stored draft opened by its EntryID and closed without saving: 1,005
  of 1,005 times, with no window shown, the front left to the person's program, and the draft as it was. So the first draft
  in an Outlook without a window shows none (`ComposeSurface.LoadWordUnseen`).
* **A draft that is open has a mail object of its own in its window.** A second object, opened by the EntryID and saved,
  leaves the window with the old text, which its next save puts back. So `update_draft` works on the mail in the window
  (`OpenDraftWindow`), and `send` goes by what the window's own mail says is unsaved.
* **Taking back a change that failed** (LTSC 2024 alone): keys typed while a custom undo record is open are in the record,
  and one `Undo` takes them back with it. A hidden bookmark set inside the record is gone with that `Undo`, and that is how
  `OneUndoStep` knows its end. `Redo` does nothing once a key was typed since. So what a person types in the moment of a
  refused update, some 0.7 seconds of typing, is lost with it, and the message says so.
* **Word keeps an undo record for one mail only** (LTSC 2024 alone), the one that somebody worked in last (Word's
  `ActiveDocument`). That mail's change is one `Undo`, also while another program is in front. A change of any other mail is
  a few: `StartCustomRecord` is not refused, `IsRecordingCustomRecord` then says no, and each edit is a step of its own. When
  somebody goes to another mail halfway, the record ends at the next edit. Four small edits were 5 `Undo`s, the first of
  which only brought the hidden bookmark back. A new text for a draft of two lines was 4, and the bookmark went with one
  more. `Document.Activate()` makes the mail the one worked in last, but over another mail it would take the front for it,
  so the product does not call it.
* **Word unseen shows less of a mail than Word in a window**: `ShapeRange` is empty, and a floating drawing's `Type` can be
  refused (`0x80004005`), though their number, place and size are there. In 6 of 6 drafts the first look at it was refused,
  and every later one was answered, also before anything was written. So a floating picture can be `[[drawing:1]]` and
  `[[picture:1]]` within one call, and the one is taken for the other (`DraftObject.Missing`, `ObjectTokens.IndexOf`). Two
  floating drawings in one paragraph can come back in the other order, so each is found by its size too.
* **Word tracks nothing that is done in a mail** (LTSC 2024 alone). A mail window has no button for Track Changes, and
  Ctrl+Shift+E and `TrackRevisions = true` leave it off, in an HTML mail and in a rich-text one. A mail whose own HTML has
  `<w:TrackRevisions/>` opens with it on, and with the tracked changes that the HTML holds. What is then written there is no
  tracked change, and what it replaces is gone. `Revisions.Count` does not show this: it is 1 in every mail.
* **Two tables that touch are kept apart by a hidden paragraph** that `Range.Text` leaves out, and text written there is
  hidden too until it is made visible.
* **A file Outlook does not take**: one of 21 MB or more is refused with "bigger than the server allows" and the mail stays
  as it was. One that another program has locked in part is refused too, but the mail then counts an attachment that cannot
  be removed, and every `Save` fails with `0x80070002`. So `DraftAttachments.Validate` reads each file to its end before a
  draft is made.
* **A reply begun in another mail program** has that program's mark on the quoted mail, and once somebody typed in it only
  its `<blockquote>` is left. A new text is refused there, and where nothing shows the quoted mail, as in a Gmail forward,
  it takes its place.
* **Outlook LTSC 2021 opens a mail low** on a screen of 1024x768, and then the pane scrolls.

**Traps for the live tests:**

* **No test machine opens a reply in the reading pane.** Outlook opens a window of its own there, with every setting, size
  and key that was tried, on both versions; why is not known. A person checks it before a release
  (`Docs/release-manual-checks.md`).
* **The first compose window of an Outlook can refuse its editor for a moment** (`0x80004005`). Ask again a second later.
* **An Outlook that ends needs 1 to 7 seconds after its last window has gone.** A tool called in that time starts a new one.
* **.NET's `Environment.TickCount` can be 16 ms ahead of the clock Windows notes the last key by**, so a run's own key looks
  like a person's. `TestInput` times its keys by Windows' clock.

Not measured: an Exchange account, and an Office in another display language.

### 4.23 Windows' updates, and the test account's mail kept whole, on `OutlookAI-Exchange`

**This is the one test machine that Windows can update**, because it alone has a network. Left alone, Windows installs
during a run and restarts as soon as its active hours end, whoever is signed in. The older policies for automatic restarts
do not stop Windows 11 ([restarts](https://learn.microsoft.com/en-us/windows/deployment/update/waas-restart)), and active
hours cover 18 of 24 hours at most.

**So every run on this VM pauses the updates first**, right after the commit is copied in, for 35 days, the longest Windows
allows. `Testbed/guest/Set-WindowsUpdates.ps1 -Pause` writes the values Settings writes and waits until Windows itself says
that it is paused
([pause](https://support.microsoft.com/en-us/windows/deployment/updates-lifecycle/pause-updates-in-windows),
[status](https://learn.microsoft.com/en-us/windows/deployment/update/waas-configure-wufb)). When Windows does not say so,
the run ends as not tested. The pause stays after the run.

* **It leaves the Microsoft Store alone, so `-Pause` switches the Store's own updates off too**, by policy
  ([AutoDownload](https://learn.microsoft.com/en-us/windows/client-management/mdm/policy-csp-applicationmanagement#allowappstoreautoupdate)).
  On a new machine a dozen of them at once kept Outlook from opening its window within 90 seconds.
* **Defender's signatures still come**, and so does a download of the version the machine already has: it takes room on the
  disk and changes nothing.
* **The summary's `updates` line** says until when the pause holds, and what the event log says of the run itself: none of
  Windows' own updates and no restart, or WINDOWS DID NOT KEEP STILL ALL THE SAME, with the time and the name of each.
  `summary.json` has it as `windowsUpdates`.
* **Not measured**: a pause over an installation that is under way. Microsoft says that it is cancelled.

**The one moment for updates.** The machine runs only while a run uses it, so paused it would never get any. One call
updates it to the end:

```
pwsh -File Testbed/host/Invoke-LiveTierOnGuest.ps1 -VMName OutlookAI-Exchange <commit> -Checkpoint <the newest checkpoint> -UpdateWindows -GreenCheckpoint <the next one's name> -FilterSuffix '&Writes=Nothing'
```

It restores the checkpoint, restarts Windows with Outlook closed, takes the pause off and installs all that Windows would
install by itself (`Set-WindowsUpdates.ps1 -Install`), with a restart after each round, until nothing is left: about 40
minutes. Then it pauses again and goes on as any run from a checkpoint: Outlook's data files and the search index made anew,
both accounts signed in, Office's licence read, the tests that write nothing, and the new checkpoint when all of that is
green. Record that checkpoint in `Testbed/testbed.json`, `exchangeVm.checkpoints`, and in the runner. When a test is red for
a reason of its own, the runner takes no checkpoint: repair the test and run again, or take it by hand from the state the
run rested on, saved and with Outlook closed.

**When it is time**: the summary's `updates` line says DUE, 35 days after the last update. Do it also before every new
checkpoint of this VM, so with every re-arm of Office (section 4.4a).

**Windows is held at the version it was installed with**, 25H2 on the machine in use, because everything here was measured on
it and Windows offers 26H2 as an automatic update. `-Install` sets the policy for it
([TargetReleaseVersion](https://learn.microsoft.com/en-us/windows/client-management/mdm/policy-csp-update#targetreleaseversion)):
`TargetReleaseVersion` 1, `ProductVersion` "Windows 11" and `TargetReleaseVersionInfo` with that version, "25H2", under
`HKLM\SOFTWARE\Policies\Microsoft\Windows\WindowsUpdate`. Security updates of 25H2 keep coming until Microsoft ends its
support. To let go of it, remove those three values and take the three lines that set them out of the script.

**The test account keeps all its mail while tests run.** A search refuses a mailbox of which Outlook keeps only part on the
PC, and the test account's own "Download email for the past" is one year. So the runner writes All while Outlook is closed,
with `Testbed/guest/Measure-OfflineWindow.ps1 -Step WritePair`, which writes only in the section that carries the test
account's address and says whether every other account's setting is as it was, or the run stops. On every way out of the run
it restarts Windows, which closes Outlook, and writes the old period back; when that fails it restores the checkpoint. The
summary's `period` line says which. So the machine rests with Outlook closed. A run that is killed does none of this: the
next one finds All where it expects the account's own period, and says to give `-Checkpoint`.

**What a red test there can be, without a fault of the product:**

* **A search or a conversation held back once**, for mail on the server that is not on this PC yet: a draft or a folder that
  a test just deleted here was still on the server. The answer gives the code with which the same call goes through, and the
  tests send it again with that code (`T2/LiveSearches.cs`).
* **A folder that was deleted comes back** under its old name, seconds later: likely Outlook puts back what the server still
  had. `LiveFolderIdentityTests` deletes it again before it makes a new one.
* **A move that Outlook refuses with an error of its own, `0x80040119`.** Seen once, and not in 120 more. The answer says
  whether the mail is still in its folder.

### 4.24 The settings an earlier OutlookAI locked

OutlookAI 3.0.0.319 to 3.1.0.325 wrote its Cached Mode settings as a policy, which holds every account at all mail whatever
the account's own settings say. The add-in takes that policy away once Outlook has started (`EarlierPolicyRemoval`), after
it has given every account the policy's values as its own. If it left out an account whose own setting is shorter, Outlook
would take that account's older mail off the PC, where OutlookAI searches it. So the whole way is run in a real Outlook with
the add-in on:

```
pwsh -File Testbed/host/Invoke-LiveTierOnGuest.ps1 -VMName OutlookAI-Exchange <commit> -EarlierPolicy -Checkpoint <the newest checkpoint>
```

**The real mailbox is not open in Outlook while anything is changed, and none of its settings are there to be changed.** The
add-in sets every account of every profile by itself at an Outlook start. An Outlook that opened the real mailbox at all
mail would fetch all of it, and with AutoArchive on it could move what it fetched off the server. So:

1. The run starts from the named checkpoint and goes back to it on every path, and is refused without `-Checkpoint`.
2. AutoArchive and "Empty Deleted Items folders when exiting Outlook" are read first, the user's own and both kinds of
   policy (`guest\mail-takers-1.log`). One that is on, or that could not be read, stops the run before anything is changed.
   They are read again before the policy is written.
3. The tested commit's add-in is installed over the checkpoint's. The profile `OutlookAI-Policy` is made with the test
   account alone, by the sign-in of section 4.21, and is the only one any Outlook opens from then on. The add-in is on for
   that sign-in, where it finds no policy, and then turned off.
4. The VM's own profile, `Outlook`, is deleted from the registry until the checkpoint brings it back, and `OutlookAI-Policy`
   is copied, so that the add-in still has two profiles to go through (`guest\earlier-policy.log`). The runner then writes
   the five policy values and their records as the earlier OutlookAI did, with the right to change them for the user.
5. The settings name the test account alone, with `machineProfile` `ExchangeGuest` (`New-LiveTestSettings.ps1
   -TestAccountAlone`): every write in a mailbox is refused, and the count tripwire watches the test account itself.

**The test**, `T2/LiveEarlierPolicyRemovalTests`, gives the account three days and no shared folders as its own settings in
both profiles, restarts Outlook under the policy with the add-in off, and writes down what Account Settings show and what
the folders hold. Then it turns the add-in on and restarts Outlook. No policy value may be left, and at the first one that
is gone both accounts already have to say all mail and shared folders. After one more restart Account Settings have to show
the same, and five minutes later no folder may hold fewer mails. Mail that goes, goes sooner: set to three days, the test
account lost its older mails within a minute. The next run has to name `-Checkpoint`, because a restored data file is older
than the server.

**What it cannot show.** Only mail older than three days could leave the PC, and the test account holds little of it: the
test says how many it found and fails when there is none. It makes none itself, because tagged mails between two runs are
against rule 4 of `AGENTS.md`'s mailbox rules. Nobody shares a mailbox with the test account, so of shared folders only the
setting is seen. Past Office's grace (section 4.4a) the runner takes only tests marked `Writes=Nothing`, and this one is
not.

### 4.25 The pane of a draft that opens behind another program

The add-in cannot wait for Outlook's `Activate` event to make a window's pane, because it does not always come. Outlook
shows the next mail in the window of the last one. When a mail's window closes while another program is in front, it stays
the active window of Outlook's own thread, and the mail that opens there next, also behind that program, gets `NewInspector`
and no `Activate`, not even when a person comes to it. So `PaneForNewWindow` also looks twice a second whether the new
window is on the screen.

`LivePaneTests.DraftsThatOpenBehindAnotherProgram_HaveTheirPane` holds a window of its own in front, has the mail server
open the drafts, and fails when a draft takes the front, because it would prove nothing then. Windows lets the program that
had the last click come to the front, so the test keeps the others from it with `LockSetForegroundWindow`.

### 4.26 Contacts in two mailboxes

What Outlook does with a contact's birthday and anniversary when the contact goes to another data file, and what
`ContactWork.KeepDays` rests on:

| What is done | What Outlook does |
| --- | --- |
| a contact moved to the other mailbox | both appointments stay in the first calendar, and the contact still holds their IDs. Every field, the picture and the notes are as they were |
| moved back and there again, its days set at its first save | nothing more |
| moved back and there again, its days set later | one more appointment for each day at every move, in the calendar it is moved out of |
| the days emptied while their appointments are in the other calendar | days from the first save: the appointments go to Deleted Items there. Days set later: they stay |
| a birthday set on a contact that has none | the appointment is made in the calendar of the mailbox the contact is in |
| a group with that contact as a member | nothing changes: it holds a name and an address |
| a move a program refuses, or whose target is deleted on the way | `0x80004004` or `0x8004010A`, and the contact is where it was, once |

So `KeepDays` empties both days of a contact that came to another mailbox and sets them again, and then deletes the old
appointments by their IDs, because Outlook does not always do it. `LiveContactToolsTests.TwoMailboxes.cs` counts Contacts,
Calendar and Deleted Items of every mailbox it may write in, before and after.

Not measured: any of this on an Exchange mailbox, where no test contact may have a birthday (`AGENTS.md`, Mailbox Safety,
rule 10), and a move that leaves the contact in both mailboxes.

### 4.27 A click that Outlook's main window takes

**Sometimes the first click on a draft behind another program does nothing but bring up Outlook's main window.** Windows
tells each window of Outlook that Outlook is active again, and now and then the main window answers by making itself the
active one. It comes over the draft in the same millisecond, and the press never reaches the button, one of Outlook's own
included. Nothing of OutlookAI's asks for it. It was seen in whole tiers, and behind two tests that show search results in
the main window and end the search with Outlook's `ClearSearch`. What in them sets it up is not known.

`LivePaneTests`' `ClickFromAnotherProgram` tells the case apart. It writes down which window got the mouse and the keyboard,
what came to the front, what the pane says and how many requests reached the stand-in. When Outlook's main window is in
front instead of the question, it says so, brings the draft back and clicks once more, and that click has to count. A click
that is lost with the draft in front fails the test: that would be the pane's.

**Hide a window of Outlook's with `ShowWindowAsync` and never with `ShowWindow`.** From another process `ShowWindow` leaves
the hidden window the active one, with the keyboard on nothing, while the main window is what a person sees. With
`ShowWindowAsync` Outlook's own thread hides it, and the main window is active again.

---

## 5. Which live tests run where

**Every live test says what it needs, per method, and each machine's filter is made from that.** `T2/LiveRunFilters.cs` in
`McpServer/OutlookAI.McpServer.Tests/` has the filters, `T1/LiveTierInventoryTests` holds the words to one closed list and
every quoted filter to the derived one, and `Tools/Checks/check-pinned-constants.ps1` holds the table below to that list.

* **`Category=Live`**: the test needs a mailbox. `Category!=Live` is what runs on the build VMs, which have no Outlook.
* **`Requires`**: what of a machine the test needs. It can have more than one.
* **`Writes=Nothing`**: the test changes nothing on the machine: no item, folder, signature or registry value, nothing on
  the user's screen. Without it a test counts as one that may write. `T1/ReadOnlyLiveTestTests` proves it from the compiled
  code of every test that carries it. A delegate or shared mailbox is read-only on every machine. A test of one that opens a
  window does not carry it all the same, so a run with `&Writes=Nothing` leaves the tests of section 4.21 out.

To the test runner a test without a trait has the value `None` for it, so no filter and no trait uses that word.

| Machine | Filter |
| --- | --- |
| `OutlookAI-Indexed` | `Category=Live&Requires!=DelegateStore&Requires!=CachedExchange` |
| `OutlookAI-Unindexed` | the same with `&Requires!=SearchIndex` |
| `OutlookAI-Exchange` | `Category=Live&Requires!=LocalSignatures&Requires!=DelegateStore&Requires!=GeneratedPopulation&Requires!=IdentityAccount&Requires!=ProbePopulation&Requires!=PstStore&Requires!=SharedMailbox` |
| the same, past Office's grace (section 4.4a) | the same with `&Writes=Nothing` |
| the same, with settings that declare `ExchangeGuest` | `Category=Live&Writes=Nothing&Requires=CachedExchange&Requires!=DelegateStore` |

The runs in the second and the third Outlook profile of `OutlookAI-Exchange` have filters of their own (sections 4.21 and
4.24). The runner types each of them.

**What the words mean:**

| Capability | What the machine must have |
| --- | --- |
| `OutlookInstance` | an Outlook to attach to, and nothing more. A live test that needs nothing else says this |
| `InteractiveDesktop` | a real desktop session, for a test that puts something on the screen |
| `AddInRegistry` | the add-in, installed and run once, so that its tuning values exist |
| `LocalSignatures` | signatures that stay on the machine. Carried by every test that writes a signature, or sets or reads an account's default one. The Exchange VM lacks it: its Office can copy signatures to the mailbox, and no sweep would take one out of there |
| `SearchIndex` | a filled Windows Search index |
| `MailAccount` | a mail account, and not only a data file |
| `Transport` | mail that goes out and comes back |
| `MultipleStores` | more than one store in the profile |
| `IdentityAccount` | a second mail account in which the write allowlist allows an identity draft (section 2.8b) |
| `SmallHubStore` | a hub of 2 to 99 items, so that a page of results means something |
| `ProbePopulation` | the items named by hand in the settings file |
| `GeneratedPopulation` | the guests' made-up data: nested folders with mail, attachments of every kind, mails over 100 KB, many senders, enough recent mail to sample |
| `PstStore` | a mailbox in a data file, whose ids and index names are a data file's |
| `SharedMailbox` | the two runs of section 4.21, and no other |
| `DelegateStore` | a mailbox that is somebody else's. Only the Exchange VM, in its second profile (section 4.21) |
| `CachedExchange` | a cached Exchange mailbox. Only the Exchange VM |

**Why no guest with data files can stand in for the last two.** The index lists the folders of somebody else's mailbox flat,
every folder in between left out, and a data file cannot be made to do that. And Outlook hands out Exchange's 70-byte ids
for a cached Exchange mailbox, so the 24-byte id that stands in an index address is refused there, while in a data file
those 24 bytes are the id itself. A stand-in would be green about a shape the real thing does not have.

**To see what a filter takes**, on any machine and without running a test: `dotnet test
McpServer/OutlookAI.McpServer.Tests/OutlookAI.McpServer.Tests.csproj --list-tests --filter "<filter>"`.

---

## 6. What the guards do, and how to read a run

**These arm themselves:**

| Guard | What it does |
| --- | --- |
| The opt-in (`LiveRunOptIn`) | no live test starts without `OUTLOOKAI_LIVE_OPT_IN` naming the computer, for that one run |
| The machine profile (`LiveWriteAccess`) | `Production`, and a settings file without the field, runs no live test. `Portable` writes in the hub, and drafts, contacts and a contacts folder in the identity store. `ExchangeTestAccount` writes in the test account alone, `ExchangeGuest` nowhere |
| Outlook's health (`LiveOutlookPreflight`) | asks Windows whether Outlook's window thread answers before any COM call, and refuses the tier within milliseconds. A hung Outlook otherwise holds a run for hours, and an aborted run skips its clean-up |
| The write allowlist (`StoreWriteAllowlist`), and on the Exchange VM the recipients (`RecipientAllowlist`) | a write outside the mailboxes the profile allows, or a mail to anybody but the test account, throws and does not run |
| The count tripwire (`LiveStoreCountTripwire`) | counts every watched store before the first live collection and after the last. No count, no tier (section 7) |
| The corpus's age (`LiveCorpusFreshness`), the hub's (`LiveHubPopulationFreshness`) | refuse when a window of dates the corpus has to fill is empty, or the hub's newest mail is too old (section 3b). They read the manifest and no mailbox |
| The mail server (`LiveMailSink`) | asks both ports before anything is sent, and refuses while the Outbox holds anything: after the run that mail could not be told from the run's own |
| The signatures (`SignatureDirectorySnapshot`, `SignatureRegistrySnapshot`) | every file's hash and every setting that chooses a signature, before and after: the user's own have to be the same |
| The sweep and the ledger (`LiveArtifactSweep`, `LiveArtifactLedger`) | every item a test makes is recorded by its EntryID. After the last collection the folders are swept by tag and marker, then each recorded item is looked up. When Outlook ended unexpectedly, the sweep runs, Outlook is restarted, and it runs again: after a crash Outlook can hold a mail that no folder lists |

**What to read.** The runner's `summary.txt` has the verdict in its first line and the reasons below it. In the run's
`console.txt`:

* **`[tripwire] live-test settings: ...`**, the first line. Another machine's name, profile or stores there means that the
  wrong settings were staged: stop.
* **`[corpus] Freshness: OK - ...`** gives each window's number of items now and at the anchor. The first is what the tests
  see.
* **`[tripwire] baseline: 3 stores, ... identified N folder(s)/M item(s)`**. What is identified was read item by item, and
  that is how much of the guard is alive. Zero means that it sees counts alone.
* **`[tripwire] post-run census ...; 0 failure(s), K note(s)`**. Notes are harmless. **A run with a baseline and no post-run
  census compared nothing.**

**A passed test may have done nothing.** The suite line in `summary.txt` says how many did their work, for example `203
passed (144 did their work, 53 NOT RUN, 6 PROVED NOTHING)`, with the reasons below it and every name in `summary.json`.
Neither changes the verdict.

* **`NOT RUN:`** the run did not ask for it: a measurement that runs only when it is selected alone, or a test for which
  this machine lacks something.
* **`PROVED NOTHING:`** the test found nothing to test, and says what would give it something. On a guest some always do:
  * `OutlookAvailabilityLiveTests`' check of the retry advice, while Outlook is healthy;
  * `ComHostSupervisionLiveTests.NoComHostSurvivesTheServer`, when no COM host was started;
  * `LiveUiSearchBackendTests`, when a policy sets the value it flips;
  * `LiveStaleIndexRowTests`, when the nested folder of somebody else's mailbox is not listed. It looks for up to five
    minutes, because Exchange brings those folders late, and writes `COM leaf matches after N walk(s)`.
* **`SKIP (user protection):`** a test stands aside for a person at the keyboard. That can only be on a working PC. On a
  test machine the same state fails the test, because it is something a run left behind.

**Two kinds of red that say more than they seem to:**

* **A mail left in the Outbox fails `LiveDisconnectRecoveryTests`**, which closes Outlook and may not do so while anything
  is queued. On a guest nothing but a test queues mail, so find out what was not delivered before the next run.
* **A refused search is asked again** by `T2/LiveSearches`, after the seconds the refusal names and a few times at most,
  because the index needs some seconds for a new mail. What is refused after that fails the test with the refusal's own
  words. On the guest without an index every search over a mailbox with mail in it is refused, and the tests there assert
  that.

**Afterwards, every time**: no tagged item in Drafts, Inbox, Sent Items, the Outbox, Deleted Items, Junk Email, the Sync
Issues folders, Contacts and Calendar; no failure in the post-run census; the signatures the same; the Outbox empty. The
runner's PROVEN or NOT PROVEN is about the first of these, the tagged items. The census has a line of its own in
`summary.txt`. Changed signatures fail the run from inside the suite, and an Outbox that still holds mail refuses the next
one. The one exception are the eight mails that the first run of section 4.21 leaves for its second.

---

## 7. The count tripwire: what to expect

**In a run that may write, everything it can decide happens outside the hub**, because the suite writes in the hub. So there a
profile whose one store is the hub is refused, and the bystander is there (section 1.3). Where the machine profile refuses
every write, the hub is counted as well. Its folders are small enough to be read item by item, and the
whole census of a guest takes well under a second.

**On a guest the first reading is the verdict**: nobody else uses the mailbox, so a loss is the suite's, and the message
says `NO RE-CENSUS IS CONFIGURED`. On the Exchange VM, whose mailboxes sync and have an owner, a suspected loss is counted
again after 30 seconds, and after 30 more. One that is still there at the first of the two fails the run, also when it is
gone at the second.

**What looks like a loss and is not, and what it cannot tell:**

* **An item moved into a folder that was only counted is reported as removed.** The census can show that an item was filed
  and not deleted only where it read both folders item by item.
* **Deleted Items, Junk Email and the Sync Issues folders empty themselves**, so fewer items there is a note. Junk Email
  counts as one of them only where the store's Inbox designates it (`McpServer/OutlookAI.Core/Com/SpecialFolders.cs`).
  Asking Outlook for it would make the folder. One that is not designated is an ordinary folder, and fewer items in it fail
  the run.
* **Contacts and appointments are counted too**, and a contact outside the test mailbox that only changed fails the run.
* **A new data file gives the holidays in a calendar new ids**, which reads as a loss. A run in which Outlook makes one ends
  red for that alone.

---

## 8. What is open, and what was measured

**An item keeps its number**: code and documents point at "section 8 item N". What is open comes first, what was measured
stands under 8a in the same run of numbers, and a number that stands in neither is not given out again.

17. **The generated data holds no HTML bodies, categories, follow-up flags or unsent drafts.** The corpus is mail with a
    subject, a body, a read state and two dates, and stays so, because every published measurement rests on its shape. The
    other populations add senders, recipients, attachments, conversations, subfolders and other kinds of item (section 3b).
    They hold no unsent draft, because a new one's first save lands in the Drafts of the profile's default store, where no
    population is built. A test that needs one of the four makes it itself.
19. **Nothing proves that a test asserted anything.** A test that found nothing says so (section 6), and
    `T1/LiveEarlyReturnGuardTests` holds the known ones to that. One that proves nothing and does not say so is found only
    by reading. Two still pass on a part they skipped without that line: `LiveAttachmentKindRecallTests`, which skips
    opening the parent mail, and `OutlookHealthLiveToolShapeTests`, which skips the advice where the index cannot be
    reached.

### 8a. What was measured

2. **Outlook accepts `@` in a store's display name** and gives it back unchanged, from a `.prf` and after a rename of the
   store's top folder alike (`Testbed/guest/Rename-OutlookStore.ps1`).
6. **Microsoft Defender scans the guests as it does any PC**: no exclusion, real-time protection on, with the signatures
   Windows was installed with, because the guests have no network. Data files, index and Outlook are all scanned during a
   test. No script changes that.
9. **`IProfAdmin` has the IID `0002031C`**, as in Microsoft's `MAPIGuid.h`. With another one the call fails in a way that
   looks as if this Office did not have it.
10. **A job's own `exit N` reaches its caller.** `Testbed/guest/Register-InteractiveTask.ps1` writes the text it is given as
    a script of its own, `work.ps1`, because Windows PowerShell reports 0 for an inline one that failed. Every live run
    hands its suite over this way.
21. **A machine whose index cannot be reached is not an unindexed one.** With the Windows Search service stopped every
    question to the index fails within 15 ms, `0x80041820`. On the unindexed guest the same question is answered, with no
    rows. Stopping the service on an indexed guest makes the first case; it needs no machine of its own.
22. **An Outlook started with administrator rights does not use Windows Search at all**, and nothing says so: no event, no
    message.

    | | With administrator rights (`RunLevel Highest`) | Without (`RunLevel Limited`) |
    | --- | --- | --- |
    | the crawl scope | no rule after 8 minutes | a root and a rule for `mapi16://{SID}/` within 8 seconds |
    | the index | nothing of Outlook's, nothing queued | the crawl begins at once |
    | `Store.IsInstantSearchEnabled` | `False` | `True` |
    | `mssprxy.dll` loaded in `OUTLOOK.EXE` | no | yes |

    **So Outlook and the live tier run without them** (`Testbed/guest/Start-OutlookUnelevated.ps1`,
    `Register-InteractiveTask.ps1 -RunLevel Limited`), both, because COM does not attach across the two levels. `-RunLevel`
    is `Highest` by default, because the installers refuse without it. **A rule alone crawls nothing**: with the scope in
    place and Outlook closed, or open with administrator rights, the count stays at zero. **When a crawl is done**: nothing
    is left to index, the catalog is idle, and the number of Outlook rows is the same at two looks.
    `Set-OutlookIndexingDisabled.ps1 -Verify` wants all three before it says `INDEXED`.
23. **Outlook asks on the screen before another program may read addresses**, on a guest without network, because Windows
    calls Defender's signatures old there: "A program is trying to access email address information stored in Outlook".
    Nobody answers it, so the run hangs. `Account.UserName` and `Account.SmtpAddress` raise it, and Microsoft's list has a
    mail's body, sender, recipients and `PropertyAccessor` too. So both guests carry the policy that allows it
    (`Testbed/guest/Set-OutlookProgrammaticAccess.ps1`, whose answer on a prepared guest is `NO-PROMPT`). When the question
    stands there all the same, a person answers it: `Testbed/host/Restart-Guest.ps1` quits no Outlook behind a visible
    dialog.
24. **How the index names a store.** Every address begins `mapi16://{SID}/<name>($<hash>)/`:
    * **The hash is Microsoft's documented store hash** (*Algorithm to Calculate the Store Hash Number*): `h = h*33 + x`
      over the blob's little-endian 32-bit words, then over what is left byte by byte. For a data file the blob is
      `Store.StoreID`, byte for byte, in Unicode and in ANSI files. For a cached Exchange mailbox it is the profile's
      `PR_MAPPING_SIGNATURE` (section 4.4a). It is written in small hex letters without leading zeros, so compare it as a
      number.
    * **A data file's `StoreID` holds the file's path.** So the hash changes when the file moves and never when the store is
      renamed, a copy at another path is another store, and one file in two profiles is one root.
    * **The name is the store's own**, its top folder's, and not the one in the profile. An ANSI file's `Store.DisplayName`
      comes back one character short, so a search by that name misses it. Two roots can have the same name, and only the
      hash tells them apart.
    * **`DIRECTORY='mapi16://{SID}/'` lists one row for each root, in 2 to 3 ms**, of empty stores and of every Outlook
      profile of the Windows user.
    * **A root is not content.** After a reset of the catalog the roots are back within 30 seconds, and a profile that is
      not open has nothing below them. `SCOPE` never matches the root's own row.
    * **A rename takes the store out of the index at once**, and Outlook brings it back under the new name with the same
      hash, about 2,000 items a minute. Of a store with folders alone only the root came back.
    * **The store's id in an item's address**, bytes 4 to 19 of its EntryID, is a data file's `PR_RECORD_KEY`. Attach a byte
      copy beside its original and Outlook gives the copy a new one; the hash stays.
    * **`Store.IsInstantSearchEnabled` can be `False` for a store whose items are in the index**, so it proves nothing
      either way.
    * **An appointment and a task have a received date in the index**, the moment they were made, and a contact has none.
25. **Outlook registers the Drafts folder it makes in a data file without an Inbox on the store's true root**, the parent of
    the top folder (`PR_PARENT_ENTRYID`), and nowhere the object model hands out. The product looks there
    (`T1/ReadOnlyFolderLookupTests`), or `discard_draft` and `update_draft` would refuse a draft that lies in such a file.
26. **How the index spells a folder's name.** Outlook accepts `%`, `/`, `\`, `*` and `?` in one. The address encodes exactly
    those five, `%25`, `%2F`, `%5C`, `%2A` and `%3F`; `System.ItemFolderPathDisplay` and `System.ItemPathDisplay` hold the
    name as it is. A `SCOPE` with the raw name matches nothing and gives no error. The rows of the folders themselves are
    cut at a `/` or `\` in the name, and no search returns those. `T2/LiveFolderNameEncodingTests` holds the real index to
    it, and `Mapi/MapiUrlSegment` is where the product does it.
27. **How it spells a store's name.** The same: a store called `q99 50% off*?x` is filed as `q99 50%25 off%2A%3Fx($...)`,
    and its display paths have the name as it is. Outlook allows no `/` and no `\` in a store's name.
28. **Outlook's own `Folder.FolderPath` escapes `%`, `\` and `/` inside a name**, as `%25`, `%5C` and `%2F`, and leaves `*`
    and `?`. Because `%` itself is escaped, undoing the three is exact. `Folders[name]` finds a name with a `/` in it.
29. **An attachment's file name stands in its address as it is, NOT encoded**, everything after `/at=<id>:`. So decode
    nothing there. A display name never reaches the address, and a mail attached to a mail has its subject without `[ ] /
    \ * ?` as its file name. Outlook refuses to write `PR_ATTACH_LONG_FILENAME`. Not measured: a `/`, `\`, `*` or `?` in the
    name, which only mail from another system can bring.
30. **Names with a space or a `/` at an end.** Outlook keeps every one exactly, and so does the index.
    * **A `SCOPE` that ends in a space matches nothing.** The folder's address with a `/` behind it does, and so does its
      parent's address with the folder's exact display path (`FolderScopeResolver`).
    * **`Folders[name]` for a name that is not there raises `0x8004010F`**, and only that answer means "no such folder". Any
      other failure ends the lookup.
31. **What a folder's id is.** In a data file it is 24 bytes: four zero bytes, the store's record key, and the folder's own
    number in that file.
    * **It outlives** a rename, a move within the store, a soft delete and a restart. A folder made again under the same
      name has a new one.
    * **The number alone is not enough**: every data file gives its standard folders the same numbers, so the Inboxes of two
      files differ only in the store's part.
    * **`GetFolderFromID` opens it without a store id**, and in small letters too.
    * **The index holds no folder's whole id, but each row's own number**: `System.ProviderItemID` is `N` and ten digits. So
      the folder's place in the index is found without Outlook: the one root whose items carry the id's store part, and
      under it the one row with that number, in 59 to 114 ms. A rename or a move shows there within 10 seconds, never at
      both places.
    * **Not measured**: IMAP and Outlook.com stores, and a store that was exported and imported.

---

## 9. Known limits

* **The hub's name is also its mail address** (`testHubStoreDisplayName`), so the hub's data file is named after its
  account.
* **Some tests need a tiny hub**, of 2 to 99 items (`Requires=SmallHubStore`), which is why the corpus is a store of its
  own.
* **The two Outlook guests show nothing of an Exchange mailbox and nothing of a mailbox that is somebody else's.** The
  Exchange VM does both, the second in an Outlook profile of its own (section 4.21).
* **Signatures that Microsoft copies between PCs are tested against stand-ins alone** (`T1/SignatureEnvironmentTests`,
  `SignatureManagerTests`, `SignatureSelectionTests`), because that is a part of Microsoft 365 Apps and no test machine has
  those. Office LTSC 2024 does it too where the four connected-experience policies are not set: on the Exchange VM a
  signature made in Outlook on the web came within three minutes, as a copy called `Name (address)`, and became the
  account's default for new mail. The policies are set on every test machine, and keep it away.
* **The test machines run Office LTSC 2024, and no later Office is tested.** No Microsoft 365 Apps, on any machine, because
  nothing here may need a subscription, so what Outlook does differently there is not seen. **Users of LTSC 2021 exist
  too**: a fault that shows there alone is a real fault, and `CP-18B-OFFICE2021` on `OutlookAI-Unindexed3` is the place to
  look for it (section 4.7a). No runner starts from it by itself. When a test behaves otherwise on a test machine than an
  Outlook elsewhere, suspect the version first (section 2.2).
* **The guests' .NET SDK is the one release `Testbed/MEDIA.md` names**, and nothing holds it equal to the one on the PC that
  builds. A difference with no reason in the code can come from there.
* **Neither the corpus nor Office's 30 days age on the two Outlook guests**, because their clocks stand still (section 4.5).
  On a machine whose clock runs, a corpus is stale within days: its windows of 1 and 7 days empty first, and `corpus-verify`
  refuses it. And an Office past its grace still starts and reads, and makes no item any more.
