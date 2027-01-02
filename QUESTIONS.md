# Open questions for the maintainer

**What this file is.** Questions that need a human decision, written down instead of blocking. Each
one states what is being asked, why it is open, the options, a recommendation, and - importantly -
**what happens by default if nobody answers**, so an unanswered question never stalls the work and is
never silently decided either.

**How to use it.** Answer inline under a question, or delete it and say what you chose. Anything
answered moves to the decision log at the bottom so the reasoning survives.

**Where decisions already made live.** `Docs/magic-numbers.md` says of a constant why it has its value. `CHANGELOG.md` carries the user-visible
half. This file is only for things that need *you*.

---

## Q1 - When to cut a release

The `## Unreleased` section has grown large: editable prompts and quick buttons, the tabbed settings
window, the writing-rules gate, model selection, Office version detection, the search truncation fix,
settings surviving uninstall, and the timing and drift-guard work. You said "no release, we have more
things to build" and that still holds as far as I know.

**Options.** Cut a minor release now and start a fresh Unreleased section; keep accumulating; or cut
a patch release purely to get the search-guidance truncation fix out, since that one silently
degrades every agent session today.

**Recommendation.** Keep accumulating while the work is this dense - a release mid-stream costs a
version bump and a changelog stamp for no user benefit, and nothing currently in Unreleased is a
field emergency. Revisit when the audit follow-ups are done.

**ANSWERED 2026-08-18: no release yet; the maintainer will say when.** I will not trigger the release
workflow autonomously regardless - the project's own rules make that an explicit-word action.

---

## Q5 - I reversed a decision that was made deliberately hours earlier

`f6b8e10` established that a default folder a store does not HAVE is not a coverage gap, and its
test said so in as many words: *"absence is not a gap, but a sweep that ended up covering NOTHING
is - whatever the reason"*. That "whatever the reason" clause was deliberate.

It stopped being right when `42497bb` made the coverage counters per store. Before, a sweep covering
nothing needed a whole profile with no arrival-path folder anywhere - vanishingly rare, so treating
it as a gap cost nothing. After, it describes an everyday PST or archive-only store, whose four
default folders are all absent: `foldersSwept: 0`, so every search naming that store reported itself
degraded. A review proved it.

So in `2c614c9` I reversed the clause: absence suppresses `nothing_swept` when it is the whole story,
while one absent folder beside one unreadable folder is still a hole, and a scope the sweep never
reached still degrades.

**Why this is a question and not just a fix.** I overrode a judgement someone made explicitly, with
its reasoning written down, a few hours after they made it. That is exactly the kind of change worth
a second opinion - the reasoning may have covered a case I did not see.

**Recommendation.** Keep the reversal. The original clause was correct for the shape of the data it
was written against and wrong for the shape that existed six commits later; the test now records
both readings so the history is legible.

**ANSWERED 2026-08-18: keep it, and CONFIRM IT ON THE PST-ONLY TESTBED.** That machine - Outlook with
no accounts and only local PSTs - is the shape where all four arrival-path folders are legitimately
absent. What to look for there: a search naming a PST store must come back complete and correct, NOT
flagged degraded. If it also reports `no_index_frontier`, that is the separate and expected finding
that the PST is not in the Windows Search index. **This verification has not been done** - it needs a
machine this session cannot reach.

## Q7 - Three follow-ups the freshness work deliberately did not decide

Raised by the agent that added the `no_index_frontier` state; none blocks anything.

**(a) `staleness.newestIndexedUtc` on an unscoped search** is still the profile-wide maximum. It is no
longer the sweep's window base, and the advice age now uses the widest per-store frontier, but the
field itself still reports the maximum - because narrowing it would make `search` and `outlook_health`
report different numbers for the same profile. Options: leave it; add
`staleness.oldestStoreFrontierUtc`; or change the field's meaning and update health to match.
*Recommendation: add the second field.* It answers the question without making two tools disagree.
**ANSWERED 2026-08-18: do this. SHIPPED** - `staleness.oldestStoreFrontierUtc`, beside the unchanged
`staleness.newestIndexedUtc`. Store-scoped search: the same value as the existing field, because one
store is in scope and its frontier is both the newest and the oldest - emitted rather than omitted so a
caller reading only the new field gets a true answer on every search shape. Unscoped: the earliest of
the per-store frontiers the sweep planner already measures, which is the figure the freshness advice has
been quoting all along. Absent when no per-store frontier was measured at all (an exhaustive search, or
an unscoped one whose store catalog could not be read); absence means "not measured", never "no lag" -
substituting the profile maximum there would put a number in the field that no store's index stands at.
Decided by the pure `MailService.OldestStoreFrontier`, all three branches pinned in T1.

**(b) The unindexed-store list is uncapped.** Every other list in this server has a cap and a has-more
flag. A profile with many unindexed PSTs would list them all, in the payload and in an advice
sentence. *Recommendation: cap it like the others* - the principle is already settled here, this is
just an omission. **ANSWERED 2026-08-18: do this. SHIPPED** - `MailService.UnindexedStoreListCap`,
derived from `SweptFolderListCap` (12) rather than written as a second 12, since both bound a name list
in the same sweep block for the same reason. The list is TRUNCATED rather than dropped, which is where
it differs from the swept-folder list: a folder list is a legibility aid and is worth nothing in part,
while each unindexed store NAME is separately actionable. Reported as `sweep.storesWithoutIndexTruncated`
and `sweep.storesWithoutIndexTotal`, and the `no_index_frontier` advice sentence names the cap and the
remainder too - capping the payload alone would have left the whole list in the prose an agent relays to
the user. T1 pins the cap, both flags, and both wordings of the sentence.

**(c) `notNeeded` now costs one ordinary sweep** in a narrow case: an unscoped search bounded to mail
older than the frontier but newer than the fallback runs a sweep where it previously did no COM work.
That is the price of `notNeeded` no longer lying on unindexed stores. *Recommendation: accept it.* Any
mitigation trades a bounded window of completeness for latency, which is the trade the standing rule
forbids. **ANSWERED 2026-08-18: accepted.**

## Q8 - The three search tiers disagree about what counts as "mail"

Audit gap B3, and the last item in the top ten I have not touched, because it is a product decision
rather than a defect.

**Primer.** A search can be answered by three different engines and they admit different item classes:

- **Index tier**: requires `System.Kind` to include `email`. Meeting requests index as `calendar`, so
  they are excluded.
- **Freshness sweep**: no class filter at all. It returns whatever is in the folder.
- **Exhaustive scan**: `PR_MESSAGE_CLASS like 'IPM.Note%'`, so no meeting requests, and **no NDRs or
  read receipts** (`REPORT.IPM.Note.*`), no `IPM.Post`, no `IPM.Sharing`.

**Why it matters.** The same query gives different item sets depending on which tier answered, and
nothing in the payload says so. A meeting request found by the sweep today vanishes once it is
indexed. The mode that exists for correctness - exhaustive - is the one blind to bounce messages, so
"did my mail bounce?" is unanswerable exactly where a user would go looking hardest.

**Options.** *(a)* Make all three admit the same set, whatever it is - one rule, one place.
*(b)* Keep the tiers different but REPORT the difference, so an agent knows a result came from a tier
that excludes meeting requests. *(c)* Define "mail" narrowly and consistently (`IPM.Note` plus
reports) and exclude calendar items everywhere. *(d)* Leave it.

**Recommendation.** *(a)*, with the set including NDRs and read receipts, because those are mail a
user asks about by name. But which classes count is your call, not mine - it changes what every
search returns, and I would rather ask than pick. `RowsDropped` already exists in the index layer and
reaches no payload, so whatever is decided, the count of what a tier refused should surface.

**ANSWERED 2026-08-18: unify all three, and prefer returning EVERYTHING where possible.** So the
admission rule is one rule in one place, as inclusive as each tier can be made - NDRs, read receipts,
meeting requests and post items included - rather than three different narrowings. Where a tier
physically cannot reach a class, that is a coverage fact to report, not a filter to leave implicit.

**SHIPPED 2026-08-18.** The rule lives in `McpServer/OutlookAI.Core/Mapi/MailItemAdmission.cs` and it is
that **an item's class never excludes it**; what bounds a search is the folder it looks in. It is
written as a method that cannot return false, so a future narrowing has to delete a call site and a T1
assertion, both of which say what is being given up - rather than quietly adding a class test next to an
item loop, which is how the three tiers drifted apart in the first place.

*An allowlist of "mail-ish" classes was considered and rejected*, and one fact decides it: the
SystemIndex carries no message-class column at all, so an allowlist could only ever be enforced in the
COM tiers - replacing one asymmetry with another, in the same payload, for the same query. Unifying
UPWARDS to the widest of the three (the sweep, which never filtered) is the only shape that leaves the
tiers agreeing.

- **Freshness sweep**: unchanged. It is the tier the other two were unified to.
- **Exhaustive scan**: the `PR_MESSAGE_CLASS like 'IPM.Note%'` clause and the `Class == 43` gate are
  both gone. It now returns bounce reports, read receipts, meeting requests and responses, posts and
  sharing invitations - the mode chosen BECAUSE completeness matters is no longer the one blind to "did
  my mail bounce?". Where a scan has no terms and no dates to restrict on it emits a predicate that
  matches every class, because `@SQL=` with no predicate is not a restriction Outlook accepts.
- **Index tier**: message-level rows are admitted whatever their `System.Kind`. `KindFilter` was renamed
  with the rule (`MessagesAndAttachments` / `MessagesOnly` / `AttachmentsOnly`, plus `MailKindOnly`
  which only store discovery uses), because names carrying the old narrowing would be the same defect
  one level down.

**What each tier still cannot reach, reported rather than implicit.** The COM tiers only enter folders
whose `DefaultItemType` is `olMailItem` - unchanged, and not a class filter: it is where mail lives. The
index tier has no folder-type column and no message-class column, so it cannot draw that same line: its
widening also admits the calendar and contact items of folders the COM tiers never open. That is
over-return rather than under-return, which is the direction the standing rule prefers, and it is
visible - every hit that is not ordinary mail carries `itemClass`, and one advice sentence names the
count and the classes when an answer holds any.

**The counts of what a tier refused now surface.** `index.rowsScanned` / `index.rowsDropped` /
`index.candidatesExhausted` are a new block on `SearchOutcome` (the last of those also closes audit gap
G6). Adding it had previously been declined on the `search` description budget; that cost does not
exist - the client cap is per string, a payload block needs no description text, and `search` measures
1791 units before and after the change. On the exhaustive side, `rowsDropped` minus `rowsUnreadable` was
exactly this item-class filter, so that difference is now **zero by construction** - which is the
machine-checkable statement that the tier admits every class.

**Not verified here**: that a real meeting request, NDR or read receipt comes back from all three tiers
on a live profile. That needs the live tier, which this work did not run.

### 2026-08-18 follow-up: the widening's one open risk, closed by construction

The commit above flagged a risk it could not settle. It is real, and it is worth stating precisely,
because the precise version is not quite the one the flag described.

Undated rows compete for `SELECT TOP n ... ORDER BY System.Message.DateReceived DESC` on terms nobody
here has measured: an appointment or a contact carries no `System.Message.DateReceived`, so where the
provider sorts a NULL under `DESC` decides whether they fill the `n`. The server-side sort that puts
them last runs on rows the provider already truncated, so it cannot recover any of it. What the commit
changed is **what happens next**:

- `include_attachment_hits: true` (THE DEFAULT) already emitted no kind predicate under a SCOPE before
  the commit, so those rows could always take slots. The post-filter then dropped them, so a
  NULLs-first provider produced a SHORT answer - and `candidatesExhausted` fired, which is the whole
  point of that counter. Loud.
- `include_attachment_hits: false` used `KindFilter.EmailOnly`, which put `System.Kind='email'` **in
  the SQL**. That shape was immune, and is not any more.
- After the commit both shapes ADMIT the undated rows, so the answer is full length and can contain no
  mail at all. **The loss stopped being visible.** That is the regression: not that displacement
  became possible, but that the one signal which would have shown it went quiet.

**The guarantee now shipped, and why it holds.** *A row the index cannot date can never reduce the
number of dated rows a search returns.* Two things could take a slot from mail and both are closed:

- **The client-side trim.** The service took the provider's first `Top` admitted rows. It now orders
  rankable rows first, by their key, with unrankable rows after them
  (`IndexOrderGuard.RankableFirst`), and trims after that - the same "undated last" convention
  `MailService` already applies when it merges sweep hits into the same list. This alone fixes every
  case where the statement was not truncated, because then every matching row is already in hand.
- **The provider-side cut.** Where the statement WAS cut off and an unrankable row came back in it,
  rankable rows may never have left the provider, and no client-side ordering can recover them. The
  service then re-runs the same statement with one added predicate that admits only rows carrying the
  ordering column, and unions the two answers. The union can only add.

The trigger is `truncated AND at least one unrankable row in the block`, and it is sound under **any**
collation, including an interleaved one: below the TOP nothing was displaced, and an unrankable row
that sorted above the cut would be IN the block by definition. Both halves are pure functions with a
T1 suite (`IndexOrderDisplacementTests`, 15 tests) that drives the real service through a scripted
provider in both collations - NULLs-first must return the mail, NULLs-last must not pay for a second
statement.

**What it costs.** Nothing when the provider sorts NULLs last (no second statement is ever issued) or
when a search carries an `after`/`before` bound (a date predicate already excludes undated rows). One
extra index statement per truncated search if NULLs sort first, on the order of 40-100 ms by the
measured shapes in `Docs/magic-numbers.md`. Plus mapping every returned row rather than the first
`Top` of them, which is pure CPU on at most 5000 rows and is what makes `index.rowsScanned` /
`index.rowsDropped` finally mean what their names say. **Measured 2026-10-03 on `OutlookAI-Indexed`,
inside a mapi `SCOPE`: NULLs sort LAST** and the floor literal is accepted - so on that provider the
second statement is never issued (`Docs/live-tier-on-the-vm.md` section 4.2e).

**What was deliberately NOT protected.** A dated meeting request, bounce report or read receipt can
still push an older mail off the end of a `Top n` list. That is the B3 decision working: under
`MailItemAdmission` those ARE mail, and they compete on the same axis as mail. Ruling that out would
mean re-narrowing the tier this decision widened.

**Rejected alternatives.** Making the ordering explicit (WS-SQL has no `NULLS LAST` and no `COALESCE`
in `ORDER BY`); a bigger over-fetch (a Calendar folder can hold more undated rows than any bounded
factor, so a safe factor does not exist); excluding undated rows outright (works, and re-narrows the
tier - it would also drop unsent items, which are mail); and running the mail-only statement as a
floor on every search (an unconditional second query that recovers less than the date-floor shape,
since a dated meeting request is not `kind='email'`).

**Two smaller items from the same commit, settled.**

1. **The `PR_MESSAGE_CLASS like '%'` predicate stays.** The question was whether a different
   always-true predicate is more clearly correct. None is, and the reason is structural: MAPI
   documents the result of a restriction over a property the message does NOT have as **undefined**,
   not false, so a row whose property is absent may be admitted or dropped at the provider's
   discretion and no predicate over that property can promise either. (Corrected 2026-08-19 - this
   read "excludes", which invites the inference that `NOT (...)` therefore admits such a row. It does
   not: negating an undefined value leaves it undefined, and that inference is what made a broken fix
   for the sweep's date restriction look viable.) A different predicate moves that risk rather than
   removing it, onto syntax this codebase has never emitted. The only construction that removes it is
   no restriction at all
   (`Folder.GetTable()` with no argument), which was considered and not taken: PR_MESSAGE_CLASS is
   required on every MAPI message and is what Outlook itself reads to choose the item type it hands
   back, so the absent case is unreachable through the object model, while dropping the filter changes
   a COM call site nothing outside a live profile can exercise and makes the reported scan engine
   (`"like"`) a claim about matching that never happened. The residual doubt is only whether the
   provider reads `%` as "any string", and that failure is loud: `GetTable` throws, the folder is
   counted skipped and a coverage gap is raised.
2. **The extra `MessageClass` read is plainly fine; no measurement needed.** The sweep's fitted cost
   model is ~19 ms per folder plus ~15 ms per item opened (215 sweeps, `Docs/magic-numbers.md`), so
   one read out of nine is ~1.7 ms per item. Steady state opens 0-5 items across all 20 arrival-path
   folders, so the whole addition is under 10 ms against a 30 s budget; the empty-index path's 380
   or so capped items add ~0.6 s to a predicted 6.0 s sweep. It cannot decide that budget either way,
   because the eight reads already there blow it first - the 200 x 4 x N worst case is ~60 s at eight
   reads before this one is counted. On the exhaustive tier it is not an addition at all: that loop
   used to read `item.Class` on every item in order to drop non-mail, so an admitted item paid nine
   reads then and pays nine now.

**Still needs a live profile** (`T2 LiveOrderKeyCollationTests`, read-only, written and NOT run):
where the provider sorts a NULL under `DESC` - which decides whether the refetch fires on every
truncated search or on none of them - and whether it accepts the `1601-01-01 00:00:00` floor literal.
Until that runs, the guarantee rests on construction rather than on measurement; the failure mode of
an unaccepted literal is a flagged short answer (`index.candidatesExhausted`), never a silent one.

## Q11 - Does an Outlook `Table` report date-time values in UTC or in local time

**Primer.** This repository now contains two opposite readings of the same variant.
`CensusTableRow.ReadUtc` (the tripwire census) takes a `DateTimeKind.Unspecified` value from a table
as already-UTC. `OutlookComSession.ReadRowDate` (the shipped exhaustive scan and freshness sweep)
takes the same value and calls `ToUniversalTime()` on it, which treats it as local. A COM-marshalled
`VT_DATE` always arrives as `Unspecified`, so exactly one of the two is wrong on any given machine,
by the size of the local UTC offset.

**Why it matters, and it is not symmetric.** In the census, being wrong is cosmetic: every value at
both ends of every comparison comes through the one method, so items still match each other, and
only the instant printed beside a departed item would be offset. In `ReadRowDate` it is not
cosmetic: the value becomes `_lastAdmittedUtc`, which becomes a resumed exhaustive scan's inclusive
"at or before" date bound. A bound two hours early skips the mail received in those two hours, and
the scan reports itself complete - in the one search mode a caller chooses BECAUSE completeness
matters.

**Options.** *(a)* Settle it with one live read and fix whichever side is wrong.
*(b)* Fix `ReadRowDate` to match the census on the documentation alone. *(c)* Leave both; the census
is self-consistent and the scan's error is bounded by the local offset.

**Recommendation.** *(a)*, and it is nearly free: `T2/LiveTableSortProbeTests` (removed since) already reports
`FirstRowReceivedUtc` through `ReadRowDate`. Reading the same item's `MailItem.ReceivedTime` beside
it in that probe answers the question for both call sites in one live read. Note that the probe has
been written and deliberately not run since 2026-08-19, so this rides along with whatever run
settles the `Table.Sort` question.

**Default if nobody answers.** Both stay as they are. The census is safe; the scan carries an
unquantified resume gap of at most one UTC offset.

**ANSWERED 2026-10-03 by measurement - option (a), and the answer is "it depends on the column's
spelling".** See the decision log below.

## Decision log

### 2027-01-02 - question 298: a call that was held back once goes through only with the code of its warning

He chose (a), for OutlookAI and for BrowserAI, which builds the same.

- **298 (a): the answer that holds a valid call back once ends with a code, and the same call goes through only when it brings that code.** It replaces
  "no code to pass" of questions 275 and 277, and "the same search again is answered" of question 284. An AI app sends equal calls side by side, and
  sends one again by itself when the answer was late, so that a call came twice never showed that anybody had read the warning. The code stands in that
  answer alone. `search`, `thread`, `send` and `fix_search` take it in `held_back_code`; BrowserAI takes it in `why`. The code of `send` for the user's
  yes, `confirm_token`, is another one and stays as it is. The writing rules get no code, because the call after them has another text, and keep to the
  order of the messages.
- **On his behalf, because the choice left it open:** the preview of a draft in Deleted Items gives no such code. Until now it counted as the moment to
  think, and the user's words sent the draft after it; now its own code sends, and the user's words alone are held back once. A preview with a code for the
  user's words would show the AI a way around the question it has just put. A call with more to warn of than its code stood below gets another code. A
  repeated search whose app has left keeps the code from nobody. And in the audit log a repair that went through this way is approved by `held_back_code`.

### 2026-12-31 - question 294: the rules for agents say what was decided and built

His answer: *"294*"*, which is (a).

- **294 (a): nine places in AGENTS.md that no longer matched are corrected, and one rule is added.** The corrected ones: the live tests run on test
  machines only; the Exchange machine has two mailboxes; Windows' updates there are held back during a live run; the clean-up after a live run reads Junk
  Email too, and says "not proven" when it could not read everything; two things the count of mails notes without failing; which packages the build uses;
  the git hooks run a copy of the check for personal data; and where Claude Code's own name stands in the code that registers the mail server. The added
  rule: before a release that changes the test machines or their documents, one test machine is built from nothing. That is his decision of
  2026-09-15, which had never been written there. No rule that protects his mail became weaker. Not chosen: the nine places alone, or leaving the file.
- **He added to it the same day:** *"But I do want the data and knowledge required to build the VMs from nothing to be in the repo. As it should all be
  reproducable. And also, our license may run out forcing us to rebuild it all."* So AGENTS.md has a section of its own for that: what stands only on
  this PC counts as missing, and what a public repository cannot hold is named with where it comes from, its version and its hash.

### 2026-12-31 - questions 290 to 293: what waits until after the release, contacts in the second made-up mailbox, a second look, and the old locks

His answer, in his words: *"293b 290b 291* 292*"*.

- **290 (b): the to-do items that cannot be finished before the release stay in `TODO.md`, marked "After the release".** They are the watch for Outlook
  hangs, Office's last reset and the volume key on the Exchange machine, and "Add to a specific project". So before the release that file is empty but
  for those three. Not chosen: a page of their own, which was advised, or deleting them.
- **291 (a): on the two offline Outlook guests, tests may also make contacts, and one contacts folder of their own, in the second made-up mailbox.** It is
  the one exception to the rule that tests write in the test mailbox alone (AGENTS.md, Mailbox Safety, rule 3), with the same marks, the same clean-up
  and the same count. With it a real Outlook can show two things: a contact moved to another mailbox, and a birthday that Outlook puts in another
  mailbox's calendar. The Exchange machine stays outside it.
- **292 (a): one more look at his own mailboxes, reading only**, first proven on the test machines. It times each step of the check before a search, per
  mailbox, and finds the one mail that his PC has and the server does not.
- **293 (b): the Outlook settings that OutlookAI 3.0.0.319 to 3.1.0.325 locked unlock by themselves when Outlook starts.** This replaces the first half of
  Q151 (a), that he sees them first. What stands of it is the order: every account first gets the same values as its own setting, and when one account
  cannot be set, nothing is unlocked. Not chosen: a button in OutlookAI Settings, which was advised, or leaving the locks.

### 2026-12-30 - decided on the maintainer's behalf while the last parts of the release were finished

None of it asked him for a choice, and each can be taken back.

- **Setup starts the mail server once itself**, beside the registration, and waits at most 15 seconds for it. An AI app gives a server 30 seconds,
  and right after an update its first start took up to 33 on a busy test machine, because the virus scanner reads every new file. Told to him.
- **The server's host is built without .NET's own defaults**, which start slower. What is lost with them is a second copy of its errors in Windows'
  event log.
- **The server is not compiled ahead.** He was first told that it would be. Then the processor time was measured twice and showed no gain, and right
  after an update a chat waited longer, so it stayed out, and that was told to him too.
- **A slow call that is asked again gets the running call's result only when no other call came in after the first one.** Otherwise it runs anew.
  BrowserAI follows the same rule, and the text both programs share did not change.
- **Outlook settings that an older OutlookAI locked: whatever question 293 brings, unlocking them is tried in a second Outlook profile on the Exchange
  machine**, with the test account alone in it, so that the real mailbox there keeps its settings. That was done the same morning and it works: Outlook
  kept all mail and all shared folders after its restart. The test account holds only two mails old enough to show a loss.
- **"Keep shared mailboxes fully cached" stays, and so does the advice to turn it on.** On the Exchange machine Outlook lacked four folders of a shared
  mailbox that its server had, and that setting was under suspicion. Outlook then made its copy of the mailbox anew seven times, five times without the
  setting and twice with it, and every folder was there each time. A new copy also brought the four back. Why a newly made Outlook profile lacked them
  twice is not known. Told to him.
- **What was written of his own mailboxes on 2026-12-29 was made vaguer:** sizes rounded, and two senders' words and a kind of alert mail taken out
  (Q185, Q190).
- **On the test machines nothing was loosened to win time.** A live run keeps its limit of 120 minutes. A run does not wait for memory that Windows
  has promised to other programs: a build failed on that once, and ran again.
- **The install files of Office LTSC 2024 were fetched from Microsoft once more and kept beside the other media of the test machines**, on disk E:. A
  test machine was built from nothing by the documents alone, and that showed they were nowhere on this PC, though the documents said they were.
- **On the Exchange machine Windows' own updates wait while a live run goes.** Windows installed one and restarted that machine in the middle of a run,
  in spite of the setting that was thought to forbid it. The machine stays on Windows 11 25H2 by policy, its security updates go on, and they are put in
  in one planned moment between runs, every 35 days or before a new checkpoint.
- **The test account on the Exchange machine keeps all its mail on that machine during a live run, and one year of it after the run.** With one year, the
  new check before a search refuses that mailbox, as it should. His permission of 2026-11-17 for that setting was for a measurement with the checkpoint
  put back afterwards, so the setting is in no checkpoint. The real mailbox there keeps its own setting.

### 2026-12-29 - what the look at his own mailboxes showed (question 276), and what six fresh readers of the new code led to

**Question 276 (a), carried out in the night: one look at his own mailboxes, reading only.** Folder by folder, Outlook and the index of
Windows Search hold the same mail, all but two of some 260,000. The two are the damaged mails of 2026-12-25, which he wants gone; they lie in a
folder of their own. So nothing on his PC asks for softer rules: a search there would be refused for those two mails alone, until that folder is
deleted and Deleted Items emptied, or `fix_search` puts them aside.

**Decided on his behalf on 2026-12-29.** Six agents who had written none of it read all the code of this release for faults, and what they found was
repaired or is being repaired. These are the choices that came with it. Each can be taken back.

- **A date in a search without a time zone** is read in the PC's own zone, and only the ISO forms are taken. Until then a bare day was a day in UTC,
  so the first hours after midnight were missing.
- **Public folders are not part of a search over everything.** The answer names them as not searched.
- **A repeated call that gets the result of an earlier one** says when that result was made. `open_in_outlook`, `goto_folder` and
  `show_search_results` never hand out an earlier result: they do something on the screen, so they do it again.
- **`send` saves a draft that is open in a window first**, and previews what it saved, so that what goes out is what the window shows.
  `discard_draft` refuses while the window holds changes that were not saved.
- **A tool that changes a mail works only on the mail that was named.** When the mail is gone and another one is only likely to be it, the tool says
  so and changes nothing.
- **Outlook 2013 and a version 17 leave the code.** Every version still in use calls itself 16.0, and no later one comes (question 223).
- **The list of Claude models in the settings is shorter.** A model somebody chose earlier keeps working, and the newest Opus at the highest effort
  stays the default.
- **An update that a power cut breaks off while it copies its files is made good by running the installer again**, not by itself. The copying took
  0.6 to 2.3 seconds on the test machines. Until then Outlook opens without OutlookAI and nothing says why; the README's troubleshooting does.
  An Outlook opened in the few seconds in which an update does copy them starts without OutlookAI too, and the next one has it.
- **When something still holds OutlookAI's files, the second update that is refused names the program**, and ends by itself after five minutes
  without an answer. Setup switches the add-in back on only when it was setup that had switched it off.
- **The server's helper process keeps the priority of the program that started it.**
- **An AI chat that stands open while OutlookAI updates is told what to do, and nothing more is built for it in this release.** The way round it is a
  small program between the AI app and the mail server that outlives an update. It would change where every AI app looks for OutlookAI, and it would
  help only from the update after this one.
- **A mailbox that was left out of Windows Search and is taken in again needs the index rebuilt, and Outlook started again after that.** Neither a
  restart of Outlook nor asking Windows Search for its mail brought it back on a test machine, and after a rebuild its mail stayed away until Outlook was
  started again. A search says so, and nothing more was built for it.
- **The mail server keeps every hit it gave for the life of a chat**, without the mail's text. A limit on their number would be one without a reason,
  and an id the AI was given would stop working.
- **Four points of taste in what a person sees:** the Settings button and the Settings window have an icon of their own, the sidebar says its name once,
  and every model in the list says what it is for. He gets a picture of each before the release.

### 2026-12-28, late evening - questions 267, 288 and 289: one rule for slow calls in both programs, the PC stays shared, setup deletes an old copy

**The maintainer's words:** *"267 coordinate that with the outlookai chat as well ofc."* (17:55, in the BrowserAI chat, after *"267\*"*) and,
about 21:05 here, *"288 c / 289\*"*

- **267, the recommended option, decided in BrowserAI's chat for both programs:** a repeated call joins one that still runs only after a `still_running` answer or when the
  caller that started it has left; otherwise both run. `send` keeps its `confirm_token`, as a written rule. The text both programs share is in
  `McpServer/README.md`.
- **288 (c):** which chat's work goes first on this PC until the release: nothing changes, all go on side by side. Not chosen: OutlookAI first, or
  equal shares.
- **289 (a):** setup deletes `.claude.json.outlookai-backup`, the copy v3.1.0.325 kept of Claude Code's configuration, once OutlookAI is registered in
  Claude Code. Not chosen: deleting it at an uninstall only, or a sentence in the README.

### 2026-12-28, evening - questions 284 to 287: each search held back once, Claude and the mail's title, IMAP mailboxes

**The maintainer's words:** *"284 drop the minute. one refusal resetted imemdiately on any call directly after it other than the call the
agrees for the same search. good plan? Is that what browserai does also? / 285 same logic as the drafts buttons. new draft creates a new
title without reading the previous one to not poison the llm context. edit drafts does read the previous one so it can possibly adjust it.
Both get the title as set by the reply. Otherwise the title would always change on replies and forwards where email etiquette would ask for
it to stay the same. Giving the agent the original as set by outlook helps it to determine if it is even desired to change it. Mostly to
keep it the same on forwards or replies, unless it is a reply to emails that have no title (that happens people do send title less emails
and that sucks). Good plan? What would you improve? / 286c / 287\*"*

- **A search without a connection: 284.** Each search is held back once, and the same search again is answered, with the time up to which the PC holds
  the mail in front. No minute. On his behalf, told to him: every search that was held back is remembered, not only the last one, because an AI sends
  several at once and would otherwise be refused without end; and the next page of a search that was answered is the same search.
- **IMAP and Outlook.com mailboxes: 287 (a).** The same rule, with the sentence that older mail can still be on the server only. Not chosen: no search
  of them, or an answer at once.
- **Claude and the title of a mail in the pane: 285, his own plan** (GitHub issue 1). Both buttons give Claude the title that Outlook set; New draft
  does not give what Claude wrote before, Edit draft gives the title as it is now. A reply or forward keeps its title unless it has none. On his
  behalf, told to him: a title that the person typed is an instruction and stays, and the status line says when Claude changed the title.
- **286 (c):** the test machines keep to 16 of the 32 processors, at night too.

### 2026-12-28, later that afternoon - questions 275 to 277, 282 and 283: held back once in place of a hard refusal, and the go for the history

**The maintainer's words, 15:43:** *"275 a refusal with the reason and an instruction to ask again within one minute to get data up to the
last contact moment with the sentence in front. This refuse once with refuse reason but continue on a second ask if you are sure with
extra explanations of the limitations pattern is used in browserai as well. Talk to that chat for more information on it. What do you
think? / 276 \* - if there are problems that would result in a refusal have it researched for root causes and report back to me. We need
to determine if this is an issue with my data that needs fixing that can be considered very weird and unlikely (I am a power user after
all), or that this is a case that could happen to more users easily that warrents either a relaxation of the refusal rules or better
tools offered for fixing it. / 277\* also ster the agent to double check why it was removed and ask the user if need be. sending already
asks the ai to ask the user or check itself if there it is really allowed to send autonomously. the goal is to steer the ai not hard
block it. if a user ask the ai to work autonomously or if the user has already given permission (or some other scenario I cannot think
where the ai judges) the ai should be able to proceed. It should jsut be instructed to at least think about it. Maybe the same refuse
once pattern for sends is also acceptable here? Waht do you think? / 282 I will just wait until we have a new release. But I want to
solve all major and minor points and have a fully clean todo list before we take the effort of running a release. So lets get to that
pixel perfect spot asap by doing parallel work. / 283 \*"*

- **Held back once (275 and 277).** BrowserAI's pattern, taken over from its chat and its code: the refusal says that the call is valid, what
  was not done and why, and that the same call sent again goes through. There is no flag and no code to pass, and what was told is remembered
  in the running mail server, so per chat.
- **A search while Outlook has no connection: 275.** Held back once with the time up to which the PC holds the mail, and then answered from what is
  on the PC, with that sentence in front. Whether it is held back once per loss of connection or once per search, with his minute, is put to him
  as question 284.
- **Sending a draft that lies in Deleted Items: 277 (a), softened as he says.** The preview says that the draft was thrown away, by whom and when
  where OutlookAI's own log knows, and asks the AI to find out why and to tell the user. A send on words given beforehand is held back once with the
  same facts, and the same call again sends. An ordinary send stays as it is: the preview is a second call already.
- **276 (a): one look at his own mailboxes**, reading only, with the root cause of everything that would be refused.
- **282 (c):** his PC stays on 3.1.0.325 until the release.
- **283 (a): the go for the rewrite of the history (Q191).** When all open work has landed, before the long round of tests: rewrite, check that no
  commit is lost and nothing personal is found, and only then replace the public history. When a check fails, stop and ask him.
  Carried out on 2026-12-31 with every check good.

### 2026-12-28, afternoon - questions 271 to 274 and 278 to 281: contacts, one release when everything is in, and two clean-ups

**The maintainer's words, 15:03:** *"280b - but: A lot of times you run for a long time to run all the test and when all is good
there are still some minor issues open. I'd rather discuss (if need be) and fix all major and minor issues before running the long
heavy test suite. Double check the todo tree is empty please. Tell me what work is left. / 281\* / 271\* / 272\* / 273 we provide only
basic CRUD tools around contacts. The calling AI then reads all values and does the merging and other smarts. Contacts are small. So
an agent can easily hold all data in context and produce merged output. I would not put that kind of high level tooling in our
outlookai product. Do you agree? / 274 build everything in one go using max paralllissation. no intermediate releases. we only
release once you are done with all the major and minor work and the todo tree is fully empty and I have decided not to add further
features. / 278\* / 279\*"*

- **The order of work (274 and 280).** Everything open goes into one release: the search that answers or refuses, the drafts,
  contacts, and every item of `TODO.md`. The long round of tests comes once, when all of it is in; until then a branch lands on its build,
  the guards, one run of the non-live suite and the live tests of what it changed. Then he does all nine manual checks (280 (b)), and
  it is published as 3.2.0 (281 (b)) once he has said that he adds nothing more.
- **How far OutlookAI may go with contacts: 271 (a).** Create, change, delete and move, in every mailbox he may write in, a shared one only
  when it is named. A deleted contact goes to Deleted Items and never further. Each contact is copied before it is touched, the copy is
  kept for 90 days on the PC, and a run can be undone. Not chosen: his own mailboxes only; reading and adding only.
- **When it asks first: 272 (a).** As with sending mail (question 257): what he ordered happens at once, what the AI picked itself it
  shows once and waits for his yes, and nothing mechanical blocks an order of his. Not chosen: a window of our own; never asking.
- **Doubles: 273, none of the three options.** OutlookAI offers plain tools, and the calling AI finds doubles and merges. So there is no
  tool for doubles, no merge, and no reading or writing of .vcf or archive files in the product. What stays is what an AI cannot do
  itself: reading every value, a list it can filter and page through, writing, the copy and the undo, and a refusal to overwrite a contact
  that changed since it was read.
- **274 is also his go** for the safety rules for contacts in `AGENTS.md`, a made-up address book on the two Outlook test guests, and test
  contacts in the test account on the Exchange VM, made and removed by the tests.
- **278 (a):** rule 9 of "Mailbox Safety" no longer names his local plan of August, which contradicted the rules above it. In its place stands
  the one thing only the plan had: a picture of the screen shows only test data.
- **279 (a):** the testbed's .NET 10 checkpoints and the two old clones may go, 67 GB, for good.

### 2026-12-27 and 28 - questions 16 and 17 of the RegisterAI chat: OutlookAI takes its own entry out, and carries RegisterAI 1.0.1

**What this is.** The maintainer's choice of 2026-12-27, 00:02, typed in the RegisterAI chat: *"16b"* and *"17\*"*, checked in that
chat's own record together with the two questions. The numbers are that chat's, not this file's.

- **Its question 16 - how does an app leave one harness out.** A harness is an AI program RegisterAI registers a mail server
  in. In all three options RegisterAI's answers name every harness it knows, so the app draws its switches from the
  answer to the call it makes at its start and keeps only the ids that are off. Options: (a) `register --except-harness codex`
  registers everywhere else and also takes the app's own entry out of Codex, one call that repairs itself -
  recommended; (b) `register` never removes anything: the same option only skips Codex, and the app takes its entry
  out itself with `unregister --harness codex` when the switch goes off, at the price that each app builds that second call and
  repeats it when it failed; (c) RegisterAI stays as it was, and the app names the harnesses that are on, after a `status`
  at every start. **(b).** So OutlookAI no longer names the others, as the entry of 2026-12-26 below left it until then.
- **Its question 17 does not concern OutlookAI:** whether that chat may take a folder it had made by mistake out of his
  DeepSeek home. (a), the option with the asterisk.
- **RegisterAI 1.0.1 is the one OutlookAI carries.** On 2026-12-27 he wrote *"release"* there at 17:04 and, about a fault found
  after 1.0.0, *"fix it now and publish 1.0.1"* at 19:14.
- **Decided on his behalf, 2026-12-28.** OutlookAI Settings have one switch per app of RegisterAI's own list, and only what
  is off is saved, so an app a later RegisterAI adds is on from its first start. The switches he already had carry over.
  Switching an app off runs its `unregister` once, whatever is there, and a start of Outlook runs it again only while our
  entry is still there or cannot be read, or the last try failed. A start shows no window about an app: what it met stands
  in the AI apps tab and in `outlook_health`. While an app is off and RegisterAI cannot list the apps it knows, nothing is
  registered at all: a call without the switch would put back the entry that the switch took out.

### 2026-12-28 - decided on the maintainer's behalf in the sweep of `TODO.md`

**What this is.** `TODO.md` held 67 items, many of them from August to November. Each was held against the code, this log and the
open branches: what was done or overtaken went, and the rest was shortened. The choices below stood open in it and have no effect
the maintainer would notice, so they were made for him. Each can be taken back.

- **The events Outlook keeps of every reply and compose** (question 256 (a)): left as it is. One run of Outlook would need some
  4,500 drafts before a draft takes half a second longer (runbook section 4.18).
- **How wide the time-zone check draws its line** (Q144): as it is. A test counts when it can reach a read of the machine's zone.
  Not chosen: a reviewed list of the five conversions that read the zone for a local value alone (kept true by hand), a zone
  parameter on those five (a product change for the tests alone), and counting only the tests' own code (it misses every test
  whose product call converts in the machine's zone). The second pass takes 3 to 5 s a run.
- **The test account's second entry on the Exchange VM**: it stays. The product lists and searches the two entries once (decision
  207 (b)), and this is the one place where that is seen on a real mailbox.
- **What the session registry does not cover** (Q118 (a)): accepted. None of it costs mail, a hang or a wrong answer.
- **"Download shared folders" when the old policy values go** (Q151 (a)): each account's own box is turned on first, so that no
  shared folder leaves the PC.
- **`SendUsingAccount` after a refused send**: not put back. It is the account `send` uses anyway, nothing is saved, and the answer
  tells the reader to check From.
- **The testbed's last Hyper-V polls**: left. They run only while a guest restarts or a new frozen checkpoint is made.
- **The empty folders `corpus-teardown` leaves in Deleted Items**: they stay, and the tool is to say that it moved them. A hub is
  rebuilt only for a new frozen checkpoint, and no test sees them.
- **The line every source file is to carry** (Q173 (b)): the licence's identifier alone, without a copyright line, because the
  maintainer's name stands only in `LICENSE` (Q186 (a)).
- **The watch for hangs of Outlook** (Q181 (d)): it ends a month after the next release if none came.

### 2026-12-28 - Q264, Q265 and Q268 to Q270, Q223 at last, and Outlook counted as finished

**What this is.** The maintainer's answers of the night of 2026-12-28, his words quoted word for word. At about 00:20 he ended
the pause of 2026-12-27 with *"resume all work"*.

- **Q268 - may test runs start while a low-priority program fills the PC.** Another chat's program, running below normal
  priority, held the PC at 99 % for hours, and by the 70 % limit of Q195 (e) no run started. Options: (a) the load check no
  longer counts programs that run at low priority, the limits on processors and memory stay - recommended; (b) that program
  is paused; (c) the tests wait. **His answer: (a)** - *"268\* and run our load as low prio as well where possible"*.
- **Q264 - what happens to what a person types in the draft while Claude works.** Options: (a) the pane holds the answer and
  asks, replace or keep - recommended; (b) the draft is locked meanwhile; (c) the answer replaces it, as in the released
  version. **His answer is a way of his own:** *"once the ai returns, can we give it the new version (if there are any changes)
  and ask the ai to account for these if that matches what it is doing. Then show a message in line of "incorporating changes
  since last AI call". Then repeat until the answer the ai gives is based on a version not touched since the last call?"*
  Decided on his behalf: the number of rounds has no limit, and Stop works in each; a round that fails leaves the draft as
  the person has it; "Draft new email" hands over only what was typed after the press, because by Q262 the earlier text must
  not come along.
- **Q223 - a draft without a flash and without taking the keyboard.** The trials on Office LTSC 2021, his own version, gave
  Word unseen in 24 of 24 fresh Outlooks. **His answer: (a)**, the "Message" page first and today's flash only when Outlook
  refuses it, with each saved draft read back, the typed keys that landed in the To line and the replies to plain-text mail
  that lost their quote repaired - *"223\* also, expect no future outlook updates. this repo can count on that. the entire
  product line is end of life."* That last sentence is a rule for the whole repository, and stands in `AGENTS.md`.
  **Added later that day:** the "Message" page cannot be used for a draft that is kept. It loads Word unseen, as measured,
  and it stays in the draft as a form of its own, so Outlook sends the mail as plain text with a `winmail.dat`: 72 of 72,
  read at the test machine's mail server. Both measurements for this question had read the arrived mails in Outlook, which
  hides that. So the first draft after each start of an Outlook with no window shows its window, as before. The rest of
  (a) needs no page: the read-back, the typed keys and the replies to plain-text mail.
- **Q265 - what a tool does when its work takes longer than an app waits.** Options: (a) every call answers within 45 seconds,
  with the result or with "still running" and a number, and one new tool fetches the result - recommended; (b) the work is
  stopped at 45 seconds; (c) a start call and a result call per slow tool. **His answer: (a)** - *"265\* - should we expire the
  results to prevent them getting stored in memory forever. discuss with me. Also, can we set these limits using the latest
  version of registerai? what are these limits? does the 45 sec. match these?"* And: *"coordinate with browserai on the slow
  tool call strategy. It might have different or better ideas. And I would like both programs to work the same."* BrowserAI
  takes over the same design: the same limit, words and waiting tool. Joining a repeated call is OutlookAI's alone, because
  two equal clicks are two clicks. RegisterAI sets no limit: DeepSeek Harness gives up after 60 seconds, Codex and the ChatGPT
  app after 300, Claude Code after 30 minutes without an answer, so 45 fits all of them.
- **Q269 - how long a finished result stays in memory.** Options: (a) one hour, fetched or not - recommended; (b) until it is
  fetched, and an hour at most; (c) until the program closes. **His answer: (b)** - *"269 the result stay in mem for max 1 hour.
  And can only be fetched once. Once fetched the mem is released. I see no reason why it should be able to fetch twice. Make
  sure the number is long random and long enough to not be guessable by other chats to prevent stealing data. Though that treat
  model is not very important."* So the number is 128 random bits, and it stands in no log and no error text.
- **Q270 - what a search over all mail does when one mailbox cannot be searched.** An Online Archive never stands in the
  Windows index, so a search over everything would refuse for ever. Options: (a) one refusal that names the mailbox and asks
  the person; after their yes OutlookAI leaves it out from then on, every answer names it, and OutlookAI Settings can undo it
  - recommended; (b) the agent leaves it out itself, in every chat again; (c) the rest is searched and the answer says what is
  missing. **His answer: (a)** - *"270\* - but re-include it after a fix ofc. Also, figure out why the mailboxes on my pc can be
  repaired. Tell me what you find. It could help improve our fix code."* So a mailbox left out is looked at again at every
  search, and takes part again as soon as the index holds it. The four mailboxes on his PC that 3.1.0.325 calls "not in the
  index" turned out whole: two are one mailbox that Outlook lists twice, two are data files that hold only contacts.

- **What Claude gets of a draft's pictures and attachments** (Q262's "full copy", worked out). Told what a second press with a
  100-page PDF costs, he wrote: *"Maybe only re-send the attachements if they change?"* and *"And a short text message for
  unchanged attachements instead?"* So a draft that is open is one conversation with Claude: the first press sends
  everything, a later one the text as it stands, only the files that are new or changed, and one line that names the
  unchanged ones. Decided on his behalf: OutlookAI sets no limit of its own on their size, because his answer to Q262 was "a
  full copy"; a file Anthropic does not take stays out and is named with its size.

### 2026-12-26, afternoon - RegisterAI is called without naming an app, and no tool call is slow any more

**What this is.** The maintainer's words, typed in the RegisterAI chat between 14:04 and 14:35, checked in that chat's own
record. They replace his answer to Q251 (b), the 60 and 700 seconds OutlookAI writes for Codex.

- **The calls.** *"I'd rather have outlookai and browserai not specify any speccific harness and just call registerai.
  Registerai then registers everything it supports and reports it if there is any issue. If at a later date we add more
  providers and harnesses to registerai I do not want to have to change the code of browserai or outlookai other than
  including the latest registerai."* And: *"I want both browserai and outlookai to register the default registerai way (all
  harnesses no specific timeouts) by default. Only if the user goes into the gui of either browserai or outlookai and there
  specify a specific harness to be enabled/disabled do I want these apps to use the advanced registerai options to set
  that."* And, on when: *"Message browserai and outlookai now to instruct them to change these calls now already."* A harness
  is an AI program RegisterAI registers a mail server in; the next one is DeepSeek Harness.
- **Slow calls.** *"instruct outlookai to make everything either fast or async for slow calls so they become fast as well."*
  The strictest harness gives up on a call after 60 seconds. How it is built is a question to him first.
- **Decided on his behalf.** The new calls stay on their own branch until RegisterAI 1.0.0 is out, because 0.4.0, which master
  carries, refuses a call without an app's name. The calls, the end of the time limits, the fast tool calls and the pin go
  into one release. An app a person switched off is left out by naming the others, in one place in the code, until RegisterAI
  can leave one out by itself (his plan for an `--except-harness`).

### 2026-12-26, later that night - Q261 to Q263, the pane's Claude, and Q223 tried on Office 2021

**What this is.** The maintainer's answers and orders between about 02:00 and 03:00, his words quoted word for word.

- **The pane's time limit.** *"Sometimes when I give instructions via the outlookai tab gui inside outlook to update a draft
  I get the error that a 2 min. timeout has occured. [...] And can we remove these and just let claude code run for
  however long it needs? Or do we need a timeout to detect cases where the underlying claude code is waiting for external
  input of sorts? And if we do, can we then extend these timeouts from 2 min. to 15 min.?"* Built as: no limit on a request
  that shows signs of life, an end after 15 minutes without any, and a Stop button.
- **The pane's model.** *"outlookai should run under the latest opus with the max effort."* So the default is the alias
  `opus`, which follows new versions, at effort max; it replaces "Claude Code decides" (2026-08-17). A model a person chose
  in Settings still wins.
- **Q261 - the idle mail servers.** The released 3.1.0.325 watches the whole folder its chat was started in, which
  7bd39736 fixed on master. Options: (a) the setting that switches the watching off in the server's registration on his PC -
  recommended; (b) the same for his whole Windows account; (c) a rebuilt 3.1.0.325; (d) wait. **His answer: (a)** - *"261\*
  should this not be a part of registerai?"* It is not: the next release needs no setting.
- **Q262 - what an AI edit keeps of a draft.** Every AI edit replaced the draft with plain text: pasted pictures, tables,
  objects and formatting were gone. Options: (a) all of it stays, and the AI sees pictures and tables - recommended; (b) the
  same without formatting; (c) only a guard that puts lost objects back at the end. **His answer, (a) and more:** *"Editting
  the draft should provide the AI with a full copy of what is currently in there. Attachements and pictures and other
  objects included. Pressing new draft should not as that would poison the context whilst the explicit task is to restart
  because it was not good enough. But, currently it is possible to accidentally click that button. Maybe once there is
  anything in the window other than wat gets inserted on window start (like the default signature) then the new draft should
  come with an "Are you sure?" prompt of sorts. Maybe have us change the text of the button for 5 sec. and having the user
  have to press it again?"* Pictures go to Claude as the text does, with a switch in Settings, on by default (decided on
  his behalf).
- **Q263 - may the AI remove a picture or table.** Options: (a) never; (b) only when asked - recommended; (c) as it judges;
  (d) each one confirmed. He gave no letter: *"Besides this all a user can alsways press ctrl+z to get back any previous
  version so the other risks are not that great not?"* Read as: in the pane the AI may leave something out, the pane names
  it, and one Ctrl+Z brings it back; through the mail server, where there is no Ctrl+Z, only what is named explicitly. He was
  told that reading. Whether Ctrl+Z brings pictures back after an AI action is unmeasured until that work measures it.
- **Closed on his behalf: the pane's Claude runs no tools.** It starts with no tools, no MCP servers, no saved transcript
  and an empty folder of OutlookAI's own.
- **Q223 stays open.** The research found that Outlook's standard "Message" page, added to the hidden mail window first,
  makes a window-less Outlook hand out Word with nothing on the screen: 85 of 85 starts on Office LTSC 2024. Options: (a) that
  page first, today's flash as the fallback - recommended; (b) OutlookAI writes the HTML itself; (c) as (a), proven on
  Office 2021 first; (d) the flash stays. **His answer:** *"What is the "Message" page? Why did we not try that before? Is
  there a price or a risk? Try it on my office version and the vm's office versions now and report back."* Tried once on
  his Office LTSC 2021 with a mail that was never saved: Word was handed out, no window showed, the keyboard stayed. The
  trials on a test machine with that version follow, and then the question goes back to him.

### 2026-12-26 - Q253, Q258, Q259 and Q260: the index searches, a count proves it is complete, and search answers or refuses

**What this is.** Q253 asked what replaces the full scan through Outlook, which kept Outlook busy for a long
time. From 2026-12-23 to 26 it grew into the question how search works at all. His words are quoted word for word.

- **His goal, 2026-12-25:** *"The goal is to get a simple system that always works perfectly or clearly refuses an
  answer. We should aim for the guarantee that if an answer comes it is always correct. With clear errors in
  refusals if search is not possible with automated fixes as offered tools."*
- **Q253 - how search knows that it is complete.** He first chose (h) on 2026-12-25: the Windows index searches, the
  number of mails per folder in Outlook and in the index is compared at every search, Outlook reads the missing
  mails, and search refuses when that is too much - with *"I do not like magic numbers"*. Q260 made it simpler.
- **Q258 - whose reading of a mail counts,** and **Q259 - when there is too much left to read.** Both withdrawn
  unanswered. Measuring for them showed that Windows' HTML reader (`nlhtml.dll`) glues the first word of a link to
  the link's address, a word to the name of the image before it, and lines with no white space between them, so
  the index misses that word: on the maintainer's PC 1 random word in 60 of received mail. A rebuild does not help,
  because mail indexed that month had the same fault. A word list of OutlookAI's own would have closed the gap. He
  chose to live with it, *"because it's already in Outlook itself. And what I want to prevent is that you're
  unable to find something using our code, but are able to find it in Outlook."*
- **Q260 - which route search takes, and what it does with mails Windows cannot read.** Options at first: (a) the
  index alone; (b) the index, Outlook for the newest mail only, and the count - recommended; (c) b, and the missing
  mails read one by one; (d) a word list of our own. He leaned to (b), and asked of its line about unreadable mails
  in every answer: *"Would that not confuse the calling agent and should that not instead be a refusal so that it
  gets fixed?"* So the question came back with (b) that line; (e) a refusal with a fix that moves the unreadable
  mails to a folder search leaves out - recommended; (f) a refusal once, after which OutlookAI remembers them.
  **His answer: (e)** - *"but make sure the agent is instructed that it should get approval from the user before a
  fix starts moving mail around."*

**What follows from it.** Before every answer OutlookAI compares, per folder searched, the mails Outlook holds with
those the index holds and those the freshness sweep read. Equal: it answers. Not equal: it refuses, says whether
Windows Search is busy, stopped or stuck or is done and cannot read some mails, and offers the repair for that. A
mailbox that is not fully kept on the PC, is still downloading, is an Online Archive or is missing from the index is
refused by name. OutlookAI asks the index what Outlook's own search box asks. The full scan goes, with its cursors and
its time limits; the fix for its filter order on the branch `stream/k2-filter-order` is not landed. The checks come
first and only report, proven on a test machine whose index is broken on purpose; the refusals follow.

**Still to be measured:** whether a clean PC has the glued words too; what the search box asks; whether Windows Search
reports its state reliably; and what cures index entries of mails that are gone, which can hide a missing mail.

### 2026-12-21, afternoon - Q9 and Q10 decided on the maintainer's behalf: a larger census identity budget, and the census's time limit as it is

**What this is.** Q9 and Q10 were written on 2026-08-20, the day the count tripwire's census - the
reading of every watched store before and after a live run - ran past its time limit on one
delegate store and refused the whole live tier. Both waited for a live run to print what the census
costs. The live runs of 2026-12-16 printed it, and on 2026-12-21 the root chat, the coordinator,
decided both on the maintainer's behalf under his rule of 2026-11-23 (the entry of 2026-11-30), each
as it recommended. Neither is his own answer, so none is quoted; their primers are restated here.

**The measurement both rest on.** The per-store census lines of the seven live runs of 2026-12-16
that reached their census, in `.work\guest-live-runs\` of his checkout, which is gitignored: 179 to
774 ms per store and pass, in `20261216-003347-indexed-4551e8e615a4`,
`20261216-060827-indexed-6f269ba17acf`, `20261216-060829-unindexed-6f269ba17acf`,
`20261216-112655-exchange-08dd3b6745a2`, `20261216-140354-indexed-17617a73c32d`,
`20261216-140356-unindexed-17617a73c32d` and `20261216-152708-exchange-ad1fad4e91da`. It is narrower
than it looks: in those stores the census identified 300 items at most - the bystander's 300, the
identity store's 8, the Exchange VM's mailbox's 4 - and counted the rest, so it says what a census
of the test machines costs, not what identifying 25,000 items in one store does.

- **Q9 - how much of a mailbox the count tripwire identifies item by item.** The census counts every
  folder of every watched store; a folder inside a budget is also walked item by item, which is what
  lets a firing say WHICH items left and prove that an item was filed rather than deleted. The budget
  was 500 items per folder and 3,000 per store, set when the walk cost five cross-process calls per
  item. Since 2026-08-20 the walk is a bulk table read, one call per 200 items, so the cost that set
  the budget had largely gone; the budget was left alone because moving it changes what the guard
  proves. A folder above it - a 4,900-item Sent Items, a 100,000-item Archive - is only counted: the
  guard sees that items left but not which, cannot tell a deletion from a filing, and misses a
  deletion that an arrival hides, in exactly the folders a runaway test would do the most damage in.
  Options: (a) leave 500 and 3,000 - the folders a person works in are covered, and every other one
  is still guarded by its count; (b) about 5,000 per folder and 25,000 per store, which covers Sent
  Items and most working folders for roughly 125 table calls per store - recommended once one live
  run had printed what the census costs; (c) a higher per-folder limit with a tight per-store budget,
  so that one huge folder cannot spend the whole allowance; (d) higher only for stores that are not
  delegate stores, which are the slow ones and the least likely to be written to; (e) no budget at
  all, where a 100,000-item Archive alone is about 550 table calls and tens of MB of EntryIDs held
  twice. **Decided on the maintainer's behalf by the root chat, 2026-12-21: (b)**, 5,000 per folder
  and 25,000 per store (`T2/CensusIdentityPlan`).
  A folder the baseline walked is walked again after the run up to four times the per-folder limit,
  now 20,000, and the census's identity time limit of 120 s per store still stops a walk that runs
  long and counts the rest.
- **Q10 - whether the census's time limit is raised, and what to do about a store that is still
  slow.** Each store's census runs on a short-lived thread of its own, and the test waits for it
  only so long - the join, already one per store. The one that ran out on 2026-08-20 was 3 minutes,
  and the refusal could not say whether the time went into the folder tree or the item walk. A live
  run costs about half an hour of a real mailbox's day, so failing at the census wastes the slot;
  raising the limit would turn a wedged Outlook into a longer wait rather than a faster answer.
  Options: (a) leave it - the term that ran long has been removed, and a repeat failure now says
  where the time went - recommended; (b) raise it to 6 to 10 minutes, so that a slower store still
  finishes and is measured; (c) a short limit for the first store and a longer one for the stores
  after it; (d) keep it, but let a slow store fall back to counts instead of refusing the tier - the
  option to avoid, because it turns a guard that fails closed into one that fails quietly.
  **Decided on the maintainer's behalf by the root chat, 2026-12-21: (a)**, no change.
  The question's 3 minutes had already become part of a larger join: since 2026-08-24 the census
  runs under 300 s, its 120 s identity time limit plus the 3 minutes every other test-helper call
  gets (`LiveOutlookTestMailer.CensusStaBudget`). Neither moves.

### 2026-12-21, later that morning - Q223 without off-screen windows and researched in depth first, Q248 as built, Q253's background job tried first, and Claude Code asks no more either

**What this is.** The coordinating chat put the three questions of the entry below that were still open to
the maintainer once more, each with a primer, its options and a recommendation, and he answered all three.
The fourth, BrowserAI's question 232, he answered in that chat. His words are quoted word for word.

- **Q223 - the one compose window per Outlook start.** Options this time: (a) Outlook's main window kept off
  the screen while agents draft - recommended until then; (b) the OutlookAI tab, which runs inside Outlook,
  loads Word and holds back the window and the focus; (c) the first draft after a start without Word; (d) Word
  loaded at a harmless moment. **His answer:** *"I do not like these offscreen positions as it confuses the user
  when he presses on the icon in the taskbar and nothing shows. What about option b? How does that work? What if
  outlook does not run at all and the agent asks the mcp server to send an email. Right now it shows outlook in
  the systray with a nice "automation is ruinning" style icon. Can we not work from that mode? Some other trick to
  start word in that mode? Can we start word ourselves programatically? Explain the entire issue and options. but
  first research in depth for a better solution."* So (a) is out, and with it every window that has a taskbar
  button and stands off the screen, even for a moment. Nothing is built before the research: whether Outlook's
  Word editor can be had in its window-less mode with nothing shown, from outside and through the add-in; whether
  OutlookAI can write a draft without that editor, as HTML of its own or with a Word it starts itself; and what an
  Outlook started minimised in the ordinary way gives. Then the question goes back to him with every way explained
  and measured. Two streams, one for each half.
- **Q248 - the pane's AI and a signature somebody else put in.** **His answer:** *"Actually. I changed my mind. If
  the user has "auto signature" swithced on the signature may be changed. Even if the current version was chosen by
  an agent before. This should simply things."* So it stays as built, (a): while "Allow the AI to automatically
  choose the correct signature" is ticked, the pane may replace the signature a mail has, and the tab and the mail
  server share nothing about who chose it. **The coordinator's reading:** he names a signature an agent chose, and
  the pane cannot tell that one from one picked by hand before its first action, so that one may be replaced too.
  Of Q162's rule "never one a person chose" there remains: a change made after the pane put a signature in, or
  while it writes, is left alone. In one case the pane still kept an agent's signature, when the AI picked the
  account's default; stream L corrects that.
- **Q253 - a full scan that takes longer than the app waits.** Options for how it runs: (a) in pieces, each with a
  marker to go on from - recommended until then; (b) as a background job that the app follows and whose result it
  gets at the end; (c) searching outside Outlook's own process, so that Outlook stays usable meanwhile. **His
  answer:** *"check if b works then ask the question again."* and *"also tell me what option c is about. why would
  outlook not be usable during a scan?"* So (b) is tried in Claude Code and in the ChatGPT app's agent with stand-in
  servers, and whether Outlook stops answering during a scan is measured; the question goes back to him with both.
  Stream K2.
- **BrowserAI's question 232 - whether Claude Code, too, runs the tools of a registered server without asking.**
  Claude Code has no command for that; it keeps it as a line in its own settings file. Options: (a) ChatGPT never
  asks and Claude Code stays as it is - recommended; (b) neither ever asks, for every server RegisterAI registers:
  it writes that line by default, in a release after 0.4.0, against its promise never to edit a program's settings
  file; (c) the same, only for people who switch it on. **His answer:** *"232b - again, for every tool from every
  mcp on every harness for every llm registerd by RegisterAI. Coordinate with outlookai to get this always works
  everywhere without asking setup across the board."* So OutlookAI's own switch becomes one for every app, on unless
  a person turns it off, and RegisterAI's rule in `AGENTS.md`, that it changes an app only through that app's own
  command line, gets this one exception. Agreed with the BrowserAI chat: from 0.4.0 one option of RegisterAI's says
  it for every app a call covers, and switching it off takes away an approval but never a stricter line that a person
  wrote. `send`'s own first refusal is Q257's subject, below.

### 2026-12-21 - the maintainer's answers to Q223, Q248, Q249, Q251, Q253, Q254, Q256 and Q257

**What this is.** Seven questions stood open after the entries of 2026-12-15, and Q257 came up on
2026-12-21. That day the maintainer answered all eight in the coordinating chat; his words are quoted
word for word. The questions as he saw them, each with its primer, options and recommendation, are in
`.work\open-questions-2026-12-15.as-of-2026-12-16.md` and `.work\question-257-closed-2026-12-21.md` of
his checkout, which is gitignored; the letters below are those files'. Q223 and Q248 he answered with
new work in place of a letter, and what it finds comes back to him under the same numbers where a real
choice is left. **He answered Q223, Q248 and Q253 again later that morning: the entry above.**

- **Q223 - the one compose window per Outlook start that still shows.** Its measurement (b) had shown a
  real loss: under Windows' default foreground lock of 200 s, in 1 of the 12 first drafts made more than
  200 s after the last input, Outlook's window took the keyboard focus from the program in front and
  kept it (`Docs/research/q149-draft-text/README.md`, stage 5). Options: (a) accept it - recommended;
  (c) the window kept off the screen or minimised while it opens; (d) no compose window, with Outlook's
  main window shown off the screen instead. **His answer, none of the three:** *"find a way to not steal
  focus and not produce a flash. There ought to be a better way. Also, I a munsure of what version I am
  running locally now. But when I use OutlookAI to draft an email and the agent is done drafting. I can
  see it in the taskbar, but the position is off-screen. So I always have to do right click move to get
  it back on screen. Maybe a side-effect?"* So acceptance is withdrawn, and a way without focus loss and
  without a flash is sought and measured.
  **The window that opens off-screen is a fault of its own, to be reproduced and fixed first.** He runs
  the release 3.1.0.325 on Office LTSC 2021. By reading that release's code - nobody has seen it happen
  on a test machine yet - `ComposeSurface.PromoteForWordEditor` moves every invisible Outlook window to
  (-32000,-32000) before Word's editor is loaded and moves none of them back, and `update_draft` did
  that on every call, also while Outlook had a window open. On master a promotion happens only while
  Outlook shows no window, once per Outlook process, and still moves nothing back. Stream N.
- **Q248 - the pane's AI and a signature changed by hand before the pane is first used on a mail.** The
  pane cannot tell the signature Outlook put in from one a person picked or an agent named, nor a
  deleted signature from one that was never there, so its first action may replace or re-add it, against
  Q162's rule. Options: (a) as built; (b) replace only the account's default signature, found by
  comparison - recommended; (c) note the signature when the mail opens. **His answer, none of the
  three:** *"Could we not devise of a way that the OutlookAI tab and the MCP server can communicate with
  eachother or leave behind intent stored in the email somewhere? Be sure however that non of that info
  leaves towards the receipients."* So the tab and the server are to share who chose a draft's
  signature, and nothing of it may reach a recipient, which is to be proven on a mail that was sent.
  Stream L measures where such a mark can live.
- **Q249 - whether the historical note in LICENSE also carries the original author's MIT notice.** 520
  of the add-in's 11,836 lines still came from the original author's one commit, about 79 of them real
  code. Options: (a) as built, a note naming the original project, its author and the link, without the
  MIT text; (b) the same note with the copyright line and the MIT permission text - recommended; (c)
  rewrite the lines that are left. **His answer: (a).** The licence branch of stream S, which also
  takes CodeQL out and ships the licence files, lands with it.
- **Q251 - timeouts in the ChatGPT registration.** Options: (a) Codex's own limits; (b) OutlookAI passes
  60 s to start and 700 s per tool at every registration, once RegisterAI can write them - recommended;
  (c) every call kept under 60 s in ChatGPT. **His answer:** *"b - coordinate with the chat named
  "browserai" for the next registerai release to incorporated this the nice way now."* RegisterAI stays
  exact and writes the value it is given; OutlookAI leaves an option out where the entry already holds
  our value or more, so a higher value set by hand stays. **The question gave him a wrong number:** it
  said Codex waits 10 s for a start and 60 s for a tool, as its documentation does. Its source says 30 s
  and 300 s (read at v0.150.0, v0.160.0, v0.170.0 and v0.179.0), so without our value only calls longer
  than 300 s are cut off. The BrowserAI chat measured it the same day, at codex-cli 0.178.0-alpha.5: with
  no limit set, a start is given up after 30 s and tried once more, and a call answered after 330 s was
  given up at 300.0 s; with 700 s set, the same call came back. At its limit Codex sends the server a
  cancellation, and progress notices do not extend the limit. The tool value may still change with Q253's
  design. The stream that built the registration carries it.
- **BrowserAI's question 231 - whether ChatGPT runs every tool without asking from the first install on.**
  What OutlookAI's own approval switch starts at was to follow it (the entry of 2026-12-15 on Q250 and
  Q252). He answered it in BrowserAI's chat the same day with **"231 b"**, nobody is asked and the switch
  starts on for every user, and then widened it: *"I want this true for everything RegisterAI registers.
  All mcp servers all tools, all projects. So also outlookai."* So the default moves into RegisterAI
  itself, from 0.4.0: it writes `default_tools_approval_mode = "approve"` where an entry in Codex has no
  such line, and a line somebody set by hand stays. OutlookAI passes the option only once a person has
  used the switch on its ChatGPT tab.
- **Q257 - whether `send` keeps a prompt of its own on other people's PCs.** Options: (a) ChatGPT asks
  before a mail is sent, everything else runs - recommended; (b) nothing asks; (c) a window of OutlookAI's
  own before a mail goes out, in every app. **His answer, none of the three:** *"The MCP server
  instructions should cleary state that the user needs to be asked as a strong steering instruction. But if
  the user gives explicit directions to the llm that it should mail something autonomously upfront then it
  should never be blocked on something mechanical."* So the server's instructions and the `send` tool tell
  the model to show the mail and ask first, and no approval setting, window or code stands in the way of a
  mail the user has told it to send by itself. **The coordinator's reading for the build:** today's
  one-time code, which refuses every first call and runs out after two minutes, stays only for a mail the
  user has not spoken about yet, without the clock; with the user's own words for it, one call sends, and
  the audit log keeps those words. Stream T.
- **Q253 - mail Windows Search has not indexed yet, in a full scan.** On a store with Instant Search the
  scan's word matching is answered by the index (`Docs/completeness-gaps.md`, F6). Options: (a) always
  the store's own matching, 5 to 9 minutes on a folder of 88,037 items; (b) that matching for recent mail
  only; (c) say in the result that the index answered; (d) the store's own matching for small scopes and
  (c) above them - recommended. **His answer:** *"a - but find a nice way to deal with slower searches.
  Maybe communicate to the model it is still running after the 10 min.? Tell me how these time limits
  work."* So a full scan reads the store itself everywhere, and how a scan that outlasts a client's time
  limit runs and reports is measured and designed before it is built. Stream K2.
- **Q254 - the copy of Python that a throwaway test step downloaded into a work folder.** **His answer:
  (b)**, delete it now. Done the same day: that one folder, checked gone.
- **Q256 - whether an agent finds out why Outlook's handle count grows with every OutlookAI call.**
  Options: (a) measure the growth per tool on the test machines, with and without the add-in, and fix it if
  OutlookAI causes it - recommended; (b) nothing now. **His answer: (a).** Stream H; `TODO.md` holds the item.

### 2026-12-15 - the maintainer's answer to Q250 and Q252: registration follows OutlookAI Settings

**What this is.** The evening after his answer to Q246, below, the maintainer said in BrowserAI's chat
how registration is to work there, and that OutlookAI is to work the same way. His words reached this
record as the coordinating chat relayed them, and are quoted word for word.

- **Q250 - whether Claude Code moves to RegisterAI as well, or keeps the add-in's own registration,
  which asked the user first; and Q252 - whether an update may register again an entry the user
  removed.** **His answer, in his words: *"I want registration (if enabled in the browserai settings
  and by default it is) to make sure the registration is re-done if need be on every install, update
  and launch so that it follows the settings as set in browserai. Communicate to outlookai that I want
  it to function there the same way."*** So OutlookAI Settings has one switch per app, Claude Code and
  the ChatGPT app, on by default; setup's helper at every install and update, the add-in at every
  Outlook start and Settings when a switch changes run one reconcile, which reads both apps with
  RegisterAI and writes only where an entry differs from the settings; Claude Code is registered
  through RegisterAI too, and the add-in's own writing of `~/.claude.json` and its ask-first question
  are gone (`CHANGELOG.md`; `McpServer/README.md`, "Registration follows OutlookAI Settings"). A
  switch turned off removes OutlookAI's entry and keeps it out at every update and start, which is
  Q252's answer.
- **What his words left open, chosen by the stream that built it, for the coordinating chat to
  confirm**: a "no" given to the old Claude Code question carries over, so that switch starts off for
  that user - every 0 a released version stored came from a person's answer or click; an `outlookai` entry OutlookAI did not write stays untouched whatever the settings say,
  RegisterAI's rule, where the old tick box took the name over; the button that adds the server to
  one project's `.mcp.json` stays the add-in's own, since it was never part of `~/.claude.json`; the
  add-in's own status fields leave `outlook_health`, whose `registration.registerAi` block now carries
  each app's setting and last check; the install folder is setup's alone, so a developer build
  registers nothing.
- **Still open**: what Codex's approval switch starts at follows his answer to BrowserAI's question
  231, and until that answer and the RegisterAI release that can set the line, OutlookAI leaves the
  line as it is; Codex's timeouts are Q251; whether `send` keeps a prompt of its own is Q247.

### 2026-12-15 - the maintainer's answer to Q246: register in the ChatGPT app the way BrowserAI does

**What this is.** The same day he answered the questions of the entry below, the maintainer answered
the one that entry left open. His answer reached this record as the coordinating chat relayed it,
and is quoted word for word.

- **Q246 - whether OutlookAI registers itself in the ChatGPT app too, the way it does in Claude
  Code.** Until then the add-in registered OutlookAI's mail server with Claude Code only, and only
  where the user chose it in OutlookAI Settings (`README.md`). BrowserAI registers its server in
  Codex, the ChatGPT app's agent, and in Claude Code through RegisterAI, the maintainer's own
  registrar: at install, after an update and from its page's buttons, removing only its own entry at
  uninstall. **His answer, in his words: *"do it the same as browserai"*.** So OutlookAI's setup now
  ships RegisterAI and runs it for Codex on every install and update, its uninstaller removes
  OutlookAI's entry, OutlookAI Settings has a ChatGPT tab with Register and Remove, and
  `outlook_health` reports RegisterAI's reading of every app (`CHANGELOG.md`, Added;
  `McpServer/README.md`). His answer is also the decision to ship his own RegisterAI, which the
  Dependencies section of `AGENTS.md` is to record. **What his words leave open was put to him with
  the work**, as Q250, whether Claude Code moves to RegisterAI as well or keeps the add-in's own
  registration, which asks the user first; Q251, Codex's tool timeouts, which `codex mcp add` cannot
  set; and Q252, whether an update may register again an entry the user removed, as BrowserAI's do.
  A fourth the chat decided under his rule: an entry of OutlookAI's that names this install's server
  in another spelling, forward slashes for one, is to count as current, in the RegisterAI release
  that carries Q251's change; until then OutlookAI keeps RegisterAI's rule, which writes such an
  entry again, and the entry on his PC is spelled as setup spells it. Whether `send` keeps a prompt
  of its own once every other tool runs without asking is Q247, his since the same day; whether
  RegisterAI gains an option for Codex's tool approval mode is a question about RegisterAI, put to
  him through BrowserAI's chat. Q250 and Q252 he answered the same evening: the entry above.

### 2026-12-15 - the maintainer's answers to Q217 to Q220, Q225, Q226, Q231, Q234, Q241 and Q245; Q246 open

**What this is.** On 2026-11-30 the coordinating chat - the coordinator - put to the maintainer the
questions it did not decide itself under his rule (the next entry), and on 2026-12-15 he answered
them. The questions as he saw them, each with its primer, options and recommendation, are in
`.work\open-questions-2026-11-18.md` of his checkout, which is gitignored, so not in a clone; the
letters below are that 2026-11-30 wording's, and for Q217, Q218, Q220, Q234 and Q241 they differ
from the 2026-11-23 wording's. His answers reached this record as the coordinator relayed them, and
only his combined answer to Q225, Q226 and Q231 is quoted, word for word. Where his words leave a
point open, the coordinator's reading is recorded too, as the chat's. Q246 is new and open.

- **Q217 - the original author's licence notice.** OutlookAI began as a copy of another developer's
  MIT-licensed OutlookAI, and about 500 of those original lines were still in the add-in when this
  was asked. MIT's one condition is that its copyright notice stays with that code; until the move to
  the FSL licence (Q173 (b), Q214) LICENSE carried it. Options: (a) keep the separate notices file,
  `THIRD-PARTY-NOTICES.txt`, that stream S had added unasked - recommended; (b) the notice at the end
  of the new LICENSE; (c) rewrite the original lines. Dropping the notice was not offered, because it
  does not meet MIT's condition. **His answer, none of the three:** no MIT notice is needed any more,
  because in his view the code is far removed from what it used to be; LICENSE ends with a short
  historical note on where the project began. Stream S carries it, with Q218.
- **Q218 - the licence files in the install folder.** The FSL licence covers the software it is
  shipped with, and the installer has never carried LICENSE, nor the notices of the packages it
  bundles; one of them, the Model Context Protocol library, is under Apache-2.0, which asks for its
  notice to travel with every copy handed out. Options: (a) the installer copies LICENSE, the notices
  file and the packages' notices into the install folder - recommended; (b) (a) plus a licence page in
  the setup wizard; (c) (a) plus a licence view in OutlookAI Settings; (d) no change. **His answer:
  (a).** Under his Q217 the original author's notice is not carried at all.
- **Q219 - the leftover test message in the Exchange VM's mailbox, now in its Deleted Items.** He had
  confirmed deleting it from that mailbox's Sent Items (Q138 (a)). The tested helper matched it by
  the ID he confirmed and its test tag and moved it to Deleted Items, but Outlook's delete did not
  purge the moved copy; nothing else in that mailbox changed - the count check flagged exactly that
  one move. In Deleted Items the message has a new ID he never confirmed, and the safety rule for
  deleting from a real mailbox needs a confirmed ID plus the exact test tag. Options: (a) he confirms
  here - recommended; (b) leave it; (c) purge it by subject, received time and size, which is weaker
  than the rule; (d) he deletes it by hand. **His answer: (a)**, his confirmation: an agent reads the
  message's new ID, tries the purge on a test item in the test account first, then purges this one.
  Stream E2 carries it.
- **Q220 - Office on the Exchange VM once its grace runs out, around 18 December.** Q206 (a) worked:
  Office's own grace reset gave a fresh 30 days, the write tests create their items again (95 of 106
  passed, and none failed to create an item), and two resets are left. Options: (a) reset each month
  until the resets are used up, with a runner that shows the grace days left and, once the grace is
  gone, runs only the tests that write nothing - recommended; (b) Microsoft 365 Apps on that VM now;
  (c) a volume key (SPLA MAK) he supplies; (d) the monthly resets alone. **His answer: (a), and once
  the free resets are used up, (c):** a volume key he supplies. That order passes over the Microsoft
  365 Apps step, which Q206 put before the key and which the Q206 paragraph of `AGENTS.md`
  (Dependencies) still puts there. Stream E2 carries it; the next reset is due before 2026-12-18.
- **Q225, Q226 and Q231 - when the add-in's AI picks a signature; answered together.** The add-in
  has a checkbox "Allow the AI to automatically choose the correct signature", on by default, and the
  AI picks the right signature - by the mail's language, for example (Q158, Q162 (b)); it is built,
  and the AI never replaces a signature someone chose by hand. **Q225** asked which replies and
  forwards it picks a signature for when they open: (a) only those a person starts and has not yet
  saved, as built - recommended; (b) every one; (c) every one but a signature an agent asked for by
  name. **Q226** asked whether it adds a signature to a draft that has none: (a) no, as built -
  recommended; (b) whenever the account has one it can use; (c) on replies and forwards only.
  **Q231** asked whether it picks one while an administrator's Group Policy or deployed setting names
  a default - under which Outlook locks its signature dialog but still lets a person pick another
  signature for one message: (a) no choice, as built - recommended; (b) per message anyway; (c) only
  for the kind of mail the setting does not cover; (d) stopped by a policy only. His answer, in his
  words: *"changing the signature should be either part of the message being created/altered through
  the mcp server or when the tab inside outlook is used to create/modify the message and the
  checkmark 'auto choose signature' is enabled (it is by default). The signature related ai stuff
  should not be involved at all when the user is manually using outlook."* So a signature changes in
  two cases only: in a message an agent creates or changes through the MCP server, and when the
  add-in's tab in Outlook creates or changes the message while that checkbox is on. **Q225:** when a
  person opens a reply or forward in Outlook by hand, the AI picks nothing - which also takes back
  the part of Q162 (b) that had it choose when a reply or forward opens. **The chat's reading, where
  his words leave it open:** for Q226, in those two cases a signature may also be added to a draft
  that had none; for Q231, the choice is per message and applies even while an administrator's
  setting names a default, as Outlook lets a person choose per message, and it never changes the
  stored signatures or defaults. Q228 (b) stands: no `manage_signature` write while such a setting
  names a default (the next entry).
- **Q234 - whether the Office crash is reported to Microsoft.** On the test machines Outlook crashed
  eight times inside Office's own code, each time while OutlookAI was making a reply or forward
  draft. The trigger is re-opening one of OutlookAI's reply or forward drafts, bringing its compose
  window up off-screen so Word's editor loads ("promoting" it), then closing it: a loop doing only
  that crashed Outlook on its 121st draft. OutlookAI itself promotes only the first draft after each
  start of an Outlook with no window, and 100 such starts made 200 drafts without a crash, which caps
  the real risk at about 3 in 100 starts. Microsoft lists no fix. Options: (a) a report with a
  two-minute reproduction and two crash dumps holding only the test machines' data - recommended;
  (b) first test whether a newer Office build fixes it, on a throwaway copy of a test machine updated
  offline - Q235's question, folded in on 2026-11-30; (c) about 200 more cold starts, for a tighter
  risk number; (d) no report. **His answer: (d)**, no report: he considers classic Outlook
  abandonware. So Q235's newer-build test is not run either. The runbook's write-up stays
  (`Docs/live-tier-on-the-vm.md` section 4.15), and so does the chat's decision of 2026-11-30 that
  OutlookAI tells the agent plainly when Outlook crashed in the middle of a draft (the next entry).
- **Q241 - the 13 agent worktrees the documents still point into, and one broken leftover.** An agent
  working in its own copy of the repository leaves a worktree with its own branch and a `.work` folder
  of run records, logs and builds, which git does not keep. On 2026-11-30 the coordinator removed 31
  merged, clean agent worktrees with their branches, each checked just before it went. 13 more were
  merged and clean, but a committed document - mostly the testbed runbook - points at them or at
  evidence inside them: console captures, a measurement and crash-repro dumps from 3 and 4 October,
  whose results the runbook states. A 14th folder was a broken leftover git no longer tracks.
  Options: (a) remove the 13 with their branches and the broken folder, each checked again just
  before it goes - recommended; (b) move the cited evidence into the main checkout's `.work` first;
  (c) keep them.
  **His answer: (a).** The documents' pointers to that October evidence then lead nowhere.
- **Q245 - the two agent worktrees whose commits never reached master.** Both are from 3 October. One
  holds 2 commits of unit tests: one pins the write paths only Exchange uses, the other makes a
  store-ID test fail if a comparison turns case-sensitive. The other holds 12 commits of follow-up work
  on folder names with unusual characters, such as a slash or a trailing space: measurements and
  fixes, some marked work in progress, far behind master. Options: (a) remove both worktrees and keep
  both branches - recommended; (b) compare each commit with master first; (c) keep both; (d) remove
  both and delete the branches. **His answer, none of the four:** finish the work on both unmerged
  branches and merge it into master cleanly.
- **Q246 - whether OutlookAI registers itself in the ChatGPT app too. Open.** New on 2026-12-15. Today
  the add-in registers OutlookAI's mail server with Claude Code only, and only where the user chooses
  in OutlookAI Settings (`README.md`). Answered the same day: the entry above.

### 2026-11-30 - 18 decisions taken on the maintainer's behalf under his rule; Q242 and Q244 resolved

**What this is.** Since 2026-11-23 the maintainer's standing rule for the agents that work for him is
that only real design choices, small choices with a large effect and choices where his intent is
unclear go to him; the coordinating chat - the coordinator - decides the rest. On 2026-11-30 the
coordinator went through Q216 to Q244 by that rule: it decided 17 of them and part of Q234, folded
Q235 into Q234, found Q242 and Q244 resolved by a read-only check, and put the rest to him - Q217,
Q218, Q219, Q220, Q225, Q226, Q231, the rest of Q234 and Q241 - together with a new one, Q245. He
answered those on 2026-12-15 (the entry above). None of the decisions below is his own answer, so
none is quoted; each is marked as decided on his behalf, and was decided as recommended unless it
says otherwise. The letters are the 2026-11-23 wording's, in
`.work\open-questions-2026-11-18.as-of-2026-11-23.md` of his checkout, which is gitignored; its
primers are restated here. The work each decision starts waited for the move of the test VMs under
way that day, because each ends in test runs. The stream that carries it is named at its end.

- **Q216 - the short store ID of an Exchange mailbox Outlook does not cache, while Outlook is
  offline.** Under Q131 and Q132 every store gets the short 28-character ID; for an Exchange mailbox
  Outlook keeps no cached copy of, that takes one read of the mailbox's top folder from the server,
  2 to 3 ms on the Exchange VM. Right after the VM resumed, Outlook said it was connected before it
  had reconnected, and a lookup of a folder ID no folder has waited about 26 seconds before failing.
  So stream K added an exception on his behalf: while Outlook says it is offline or disconnected it
  does not read, and such a store keeps its long ID - which still works - until Outlook reconnects; a
  short ID handed out earlier for that store is refused until then. Directions: (1) keep the
  exception as built; (2) remove it and always read, risking an unmeasured wait inside the health
  check's 5-second budget; (3) never read these stores' top folders, as before, so that their long IDs
  change whenever the caching mode does; (4) read the top folder only when a tool asks for that
  store's ID; (5) measure first: a cold read in an Outlook with no window, and a read with the server
  unreachable. **Decided on his behalf: (1), then (5)**: the exception stays, and a cold read is
  measured at the next Exchange VM session that restarts Outlook anyway. Stream E2.
- **Q221 - the signature tests on the Exchange VM.** Q194's second roaming run showed Office LTSC 2024
  picking up a signature made in Outlook on the web once the testbed's four connected-experience
  policy values were removed. The signature tests are excluded on the Exchange VM, because a roaming
  copy could change what they measure. Directions: (a) keep them excluded there; (b) allow them only
  while a check confirms the four policy values are present; (c) make the VM a deliberate roaming
  testbed, with tests of its own. **Decided on his behalf: (a)**: the Outlook test machines already
  cover signatures, and roaming is understood. No change.
- **Q222 - the spacing of draft text written above a signature.** Q211 (b) asked to measure first what
  Outlook's own compose window does with typed text: stream N found Word's Normal style, Aptos 12 pt,
  no space before or after, one paragraph per line. OutlookAI's drafts without a signature match
  that; with one, the text goes into the signature's first paragraph and takes its "Normal (Web)"
  style, 5 pt before and after, and several lines go in as one paragraph with soft line breaks.
  Directions: (a) give the inserted text the document's Normal style; (b) insert the text before
  applying the signature; (c) (a), plus one paragraph per line; (d) leave it. **Decided on his
  behalf: (a)**, with a layout check in the live tests. Stream N.
- **Q223 - the one compose window per Outlook start that still shows.** Under Q208 B a draft shows a
  compose window at most once per Outlook start, and never while his Outlook window is open: over 170
  drafts in 22 starts, the first draft of each of the 18 starts with no Outlook window showed its
  window near the top left for 81 to 410 ms, and a stand-in for his own program, typing in the
  foreground throughout 30 drafts, lost none of its 1,090 keys. The test machines never time out the
  foreground lock, whose Windows default is 200 s, so whether that window takes focus after more than
  200 s without input is unmeasured. Directions: (a) accept it, as Q208 B decided; (b) measure once
  with Windows' default foreground-lock timeout, after more than 200 s without input; (c) place the
  window off-screen, or minimise it, before activating it; (d) a shown but parked Outlook main window
  as the pin. **Decided on his behalf: (a) and (b).** Stream N.
- **Q224 - the warm-ups the add-in runs after each AI action.** Q182 (a) removed the warm-up the
  add-in ran at every Outlook start. Stream M found the same `WarmUp()` called in four more places in
  `Services/ClaudeServices.cs`, after AI actions; they likely do not stay warm either, and each would
  make a model request (inferred from the code, not measured). Directions: (a) remove them; (b)
  measure first; (c) keep them. **Decided on his behalf: (a)**, for Q182's reason. Stream M or R1.
- **Q227 - two records of "OutlookAI started this Outlook".** Stream N's session list for drafting
  (Q208 B) and stream M's start record for the hang report (Q176 (c)) each record it, and
  `outlook_health` shows both. The start record is written under the start lock, before anything can
  hang; the session list only once the connection has finished. So the two can disagree, and when a
  start hangs only the start record knows. Directions: (a) keep both; (b) the health check uses the
  session list only; (c) the session list takes its answer from the start record; (d) move the start
  record into the session list's file. **Decided on his behalf: (c).** Stream M or R1.
- **Q228 - signature changes while an organisation's setting names a default.** Under a Group Policy
  or a setting deployed into the registry that names a default, Outlook locks its whole Signatures
  dialog - the list, New, Delete, Save, Rename and the default boxes (measured by stream L) - and Q156
  allows only what Outlook allows. `manage_signature` refused changing a default and deleting the
  signature the setting names, under both kinds, and allowed the rest; Q204 (a) already refuses every
  change while a policy turns signatures off. Directions: (a) leave those two refusals; (b) refuse
  every `manage_signature` write while such a setting names a default; (c) refuse creating and
  deleting, but allow editing in place. **Decided on his behalf: (b)**, as Outlook's dialog does and as
  Q204 (a) does. Stream L or R1.
- **Q229 - a search read page by page repeats or skips mail, a bug on master.** When a search has more
  results than fit on a page, the next page carries on after the last mail returned, back in time by
  received time. Stream K2's live test on the Exchange VM found two bugs in that hand-over: when more
  mails share one received time than fit on a page, the following pages alternate between the same
  mails and never reach the rest - normal in an Exchange Sent Items, which stamps every copy sent
  within one minute with that whole minute; and the next page is limited to whole seconds while the
  hand-over time has milliseconds, so mail from earlier in that second is never returned (the cause
  inferred from the order the rest came in). Directions: (a) fix both in the search: hand over at
  whole seconds, include that whole second in the next page, and carry forward the mails already
  returned in it, so that none comes twice; (b) switch the folder to the search's unsorted mode when
  a page does not move on; (c) only stop the repeating; (d) bigger pages in the test. **Decided on his
  behalf: (a)**, proven on the Exchange VM. Stream K2.
- **Q230 - Outlook's tooltips counted as windows a user can see.** One morning's compose test failures,
  "user-visible windows 1 -> 3", were an Outlook tooltip and its shadow under the test machine's mouse
  pointer. OutlookAI counts the Outlook windows a user can see in the tests, and in one product step
  that closes invisible windows OutlookAI left behind and does nothing while the count is above 0.
  Directions: (a) the count ignores tooltips and their shadows; (b) only the tests ignore them; (c)
  move the mouse pointer off Outlook before the tests; (d) (a), plus finding out why a draft makes the
  tooltip show. **Decided on his behalf: (a).** Stream R2c.
- **Q232 - the scripts' self-test helpers, the last big piece of duplicated code (Q154).** About 40
  scripts each define their own assertion helpers for their `-SelfTest`: 18 copies of `Test-Case` in 7
  shapes (1,377 calls), 25 of `Check` in 13 shapes (1,146 calls), and 17 of `Pass` and `Fail`. The
  shapes differ in what they treat as equal, so one shared helper changes what some cases check.
  Directions: (1) one strict shared set under new names, converted script by script, each step proven
  on the build VM, a case that passed only loosely fixed in its step; (2) one shared name per group of
  identical copies; (3) the commonest shape keeps the plain name; (4) exempt self-test helpers from
  the rule; (5) (1), started later. **Decided on his behalf: (1)**, the largest groups first. Stream
  R2c.
- **Q233 - the two draft tools' results declare the same 15 fields (Q154).** `DraftOutcome` and
  `UpdateDraftOutcome` each declare the same 15 fields of the JSON every draft tool returns; the code
  that fills them is shared. A base class would move those fields into one block and change the field
  order an agent sees. Directions: (a) leave them, as an exception for data shapes whose logic is
  shared - recommended; (b) a base class, with the new field order; (c) a base class that keeps
  today's order, by numbering every field's position; (d) one result type for both tools. **Decided on
  his behalf: (c), not the recommended (a)**: one shared base that keeps today's JSON field order, so
  no exception to the no-duplication rule is needed. Stream R1.
- **Q234 - Outlook crashing in Office's own code while OutlookAI makes replies and forwards; in
  part.** Its primer is with his answer in the entry above. Of the 2026-11-23 directions, (b) -
  **decided on his behalf:** when Outlook dies in the middle of making a draft, OutlookAI tells the
  agent plainly that Outlook crashed, instead of only that the draft could not be created. Stream K2.
  Whether to report the crash to Microsoft went to him, reworded (the entry above).
- **Q235 - does a newer Office build fix that crash?** The test machines are offline, so their Office
  was never updated; Microsoft has released two newer LTSC builds and publishes no fixed-issues notes
  for them, so only a test would tell, and staging the update as new media needs his word
  (`Testbed/MEDIA.md`). **Folded into Q234:** testing a newer build before reporting became option (b)
  of its 2026-11-30 wording. He chose no report, so that test is not run (the entry above).
- **Q236 - test VM memory.** Each VM's memory and processor settings are stored in its snapshots and
  come back with every restore, so every change to them means new snapshots - for the Outlook test VMs
  a re-freeze of their clocks (Q130). A build VM never needed more than 4.2 GB in 275 past runs.
  Directions: (a) dynamic memory for the build VMs, in their next base snapshot; (b) the Exchange VM
  dynamic too; (c) a ceiling for the Outlook test VMs, at their next re-freeze; (d) code only: the
  runners count each VM at its realistic size in a memory budget before starting it, so runs queue
  instead of piling up; (e) leave it. **Decided on his behalf: (d)**; (a) to (c) wait for the next
  base rebuild or re-freeze that is needed anyway. Stream Q.
- **Q237 - making the test VMs yield the CPU to his own programs.** On Windows 11, Windows itself
  schedules the VMs, so Hyper-V's own CPU caps and weights are not enforced - a 25 % cap changed
  nothing measured - and a VM's virtual processors run above every normal program thread.
  Directions: (a) a CPU budget in the runners: at most 12 of the host's 32 logical processors in
  running test VMs at any time, on top of the 70 % load rule (Q195 (e)); (b) fewer virtual processors
  per VM, in new snapshots; (c) trim the build VMs' own background work; (d) an elevated task that
  confines each VM's process; (e) leave it at the 70 % rule. **Decided on his behalf: (a)**; (b) and
  (c) wait for the next base rebuild or re-freeze. Stream Q.
  **On 2026-12-28 the 12 became 16, half of the host, also decided on his behalf.** A release's three
  runs need exactly 16, so with 12 one always waited. A VM's virtual processors run above a normal
  program only about half the time they work, and four busy normal threads beside test VMs at work, on a
  PC 100 % busy, got 92 to 97 % of a processor each. Not measured: four VMs busy with all their
  processors, and a program of his that wants more than the other 16. His 70 % rule and the pause switch
  are unchanged. Stream T.
- **Q238 - WMI polling load.** One "list all processes" query to Windows' management service costs
  0.6 to 0.8 s of CPU on the host. OutlookAI's tools make almost no such queries since the runners'
  polling was cut on 2026-11-18, and the service's remaining load came from two programs of his own.
  Directions: (a) a guard that refuses the expensive WMI queries - `Win32_Process`, and
  `Win32_OperatingSystem` with every property - anywhere in OutlookAI's code and scripts; (b) two
  small cuts when that code is next touched; (c) settings in his two programs, his to try; (d)
  nothing. **Decided on his behalf: (a)**, and (b) when that code is next touched; (c) is his own.
  Stream Q.
- **Q239 - a leftover data store frozen into every Outlook test VM since 3 October.** A data file that
  a since-deleted script attached before each live run was attached when the snapshots of 3 October
  were taken, so every frozen snapshot since carries it; it holds only an empty Deleted Items, no
  settings file names it, and every run has passed with it. Directions: (1) leave it, and record in
  the runbook where it came from; (2) detach it at the next re-freeze that is needed anyway; (3)
  re-freeze both test VMs now for it. **Decided on his behalf: (1)**, done: the runbook records it
  (`Docs/live-tier-on-the-vm.md` section 4.5b, landed 2026-11-20); (2) waits for the next re-freeze,
  and `TODO.md` holds it.
- **Q240 - the Outlook test VMs' frozen clock jumps to the real date 38 to 54 minutes into a run.**
  Windows compares its clock with the VM's hardware clock about once an hour, from an hour after
  boot, and corrects any gap over a minute; the hardware clock follows the host's real time, a
  restore does not take it back, and every frozen snapshot was taken less than an hour after its
  boot, so in a long run the clock jumps about 46 days to the real date. Stream Q measured a fix on a
  throwaway copy: turning that hourly check off right after the restore kept the clock frozen for the
  52 minutes watched. Directions: (a) the runner turns the hourly check off after every restore, and
  refuses to run the tests if it did not take; (b) bake that into new frozen snapshots; (c) set the
  hardware clock to the frozen time after every restore; (d) Windows' time service with no time
  source; (e) keep runs short. **Decided on his behalf: (a)**; (b) waits for the next re-freeze.
  Stream Q.
- **Q242 - which store in his Outlook will not open. Resolved.** Asked on 2026-11-23 with Q243, when
  on his workstation every search with no store and folder, the health check and the reading of an
  index hit failed with 0x80040111, which from a store means that its logon failed. A read-only
  check through the session's own OutlookAI tools on 2026-11-30 found the fault gone since an Outlook
  restart: the health check reached every store, a search with no store or folder ran its live sweep,
  and the folder list returned every store. Reading a search hit was not tested, because it opens an
  item. One sample. The check did not establish which store had failed.
- **Q243 - one store that will not open breaks every unscoped search, a bug on master too.** OutlookAI
  walks Outlook's list of stores for several jobs. Fetching a store Outlook cannot open fails, and the
  walk is not protected at that call, so the whole job fails: a search with no store and folder, the
  health check, and reading or replying to an index hit. Master had the same unprotected fetch, and
  two misleading messages. Directions: (a) protect each fetch, loop by loop - the same fix copied into
  five loops; (b) one shared store walker that every walk uses, which skips a store that will not
  open, labels it with its error and goes on; (c) a search hit takes its store from the store it was
  opened in; (d) honest diagnostics; (e) `store_id` lookups that survive a failed list, unnecessary
  once (b) is in. **Decided on his behalf: (b), (c) and (d)**: one shared guarded store walker in Core,
  used by every walk; a search hit takes its StoreID from the store it was opened in; the health check
  separates "cannot attach" from "a store will not open", names the store and decodes its error; and
  master's two misleading messages are corrected. Stream R1.
- **Q244 - Windows Search took in no new mail. Resolved.** On 2026-11-23 the index of his mail had
  taken in nothing new since that afternoon, and the helper that feeds it Outlook's mail had stopped
  starting; OutlookAI only reads the index. Checked read-only on 2026-11-30: the index takes in
  new mail again, a few minutes behind.

### 2026-11-18 - the maintainer's answers to Q138, Q163 to Q182 and Q194 to Q215

**What this is.** Forty-two questions went to the maintainer on 2026-11-18, and he sent 41 one-line
answers the same day; two more were asked and answered that day too: Q214, raised by his answer to
Q173, and Q215, raised by the work on Q166. The questions as asked, each with its primer, context,
directions and recommendation, are in `.work\open-questions-2026-11-18.md` of his checkout, which
is gitignored, so not in a clone; what the decisions rest on is restated here, with placeholders
where the questions named real mailboxes. Words in quotes are his, verbatim, spelling included.
Where he answered "rec", the recommendation he had been given was taken, and it is spelled out.
Five of the 42 did not end in a plain one-line decision:
- **Q172 and Q173** drew questions back from him, and were decided the same day after follow-ups;
  the exchanges are quoted below.
- **Q197 and Q199**, which concern CodeQL alone, are superseded by Q173 (b). Q197's line, which
  arrived as *"ec"*, needs no confirming now.
- **Q183** asked for an action of his, not a decision; it was done the same day.

One decision was taken on his behalf the same day, under his answer to Q131 and Q132; it is
recorded with Q207.

#### Code sharing - Q163 to Q172, Q215

**Primer.** Q154 (2026-11-17) made "no code duplicated" a rule and let the add-in reference
OutlookAI.Core's net48 build "behind a small interface". A read-only survey of master 050e734 found
73 groups of duplicated code (`.work\dup-survey-2026-11\` of his checkout). These ten asked how the
refactor goes, and Q215 followed from one of them; `TODO.md` holds the refactor.

- **Q163 - logic only the add-in runs.** Some pure code is used by the add-in alone: the update
  schedule, the decision whether to register the MCP server, the prompt checks, the settings
  reconciler. The tests cannot reference the add-in, so they compile those source files in.
  *"163 a"*. **Decided: (a)**: it moves into Core, in a section of its own for the add-in - one
  reference and no shared source files, though Core is then no longer purely neutral between the
  server and the add-in.
- **Q164 - what "behind a small interface" means.** Core also holds code that must never run inside
  Outlook's own process, where the add-in runs - its Outlook connection, its COM thread, the index
  search - because a crash there takes Outlook down. *"164 a"*. **Decided: (a)**: one public part of
  Core that the add-in may use, held to that by a text check; nothing in it connects to Outlook,
  starts a COM thread or opens the index. No C# interface and factory, and no bridge DLL.
- **Q165 - which copy wins where the copies have drifted apart.** Core's copies are newer and
  live-tested: they release COM objects the add-in leaks, and embed signature pictures the add-in
  probably leaves as file links. One difference shows: Core writes a line break as a soft break, the
  add-in's AI pane as a new paragraph. *"165 c"*. **Decided: (c)**: Core wins for robustness fixes;
  a difference a person can see is measured on a test machine first.
- **Q166 - how far the rule reaches into PowerShell.** The scripts copy helpers on purpose - the
  worst case is one wrapper, copied 15 times - because some scripts travel alone to a VM (the setup
  disk carries one file), and the Windows PowerShell 5.1 check sees only helpers in the same file.
  *"166 b"*. **Decided: (b)**: a module for the scripts that travel with others, and a check that
  fails when a copy in a script that travels alone differs from the module. The "module" became a
  file the scripts dot-source: stream R2 measured that under Windows PowerShell 5.1 the helpers
  cannot be a .psm1 module, because the module's scope loses the callers' error settings. Where the
  file lives is Q215.
- **Q215 - where Q166 (b)'s shared file lives.** A new question, raised by stream R2's work on
  Q166 (b) and answered the same day. Directions: (a) `Testbed/guest/` - the routes that copy
  scripts to the VMs stay as they are, and `Tools/` starts depending on `Testbed/`; (b) `Tools/`,
  with every route that copies scripts to a guest also copying the file; (c) a new top-level folder,
  delivered as in (b); (d) only the host's scripts share it, for now; (e) two files kept identical.
  *"215 rec"*. **Decided: the recommendation, (a)**: the file lives in `Testbed/guest/`.
- **Q167 - how the add-in's build gets Core.** The add-in is an old-style Office project, built only
  by the two scripts that keep it from registering itself in his Outlook (Q81). *"167 a"*.
  **Decided: (a)**: a project reference, as the add-in had to PolicyWriter until Q145 (a), with
  package restore added to both scripts, and Core added to the Visual Studio solution so that F5
  still works. That changes `AGENTS.md`'s rule that the solution holds only the add-in; the stream
  that builds it changes the rule.
- **Q168 - testing the add-in's AI pane.** Nothing tests the pane today - the test VMs only prove
  that the add-in loads - and its signature and draft code is moving into Core. *"168 b"*.
  **Decided: (b)**, over the recommended (c) plus (a): the pane is automated on a test VM - real
  coverage, at the cost of a new automation entry point in the shipped add-in.
- **Q169 - where shared test code lives.** One test helper exists 18 times, 17 of them identical,
  and another 13 times; the repair tools (`OutlookAI.RemediationTools`) share code with the tests
  too. *"169 rec (your recommendation)"*. **Decided: the recommendation**: (c), a shared folder in
  the test project for code only the tests use and a test-support project for what the tools share
  with them - or only (a), the folder, if the tools share no code with the tests once Q170 (a) has
  deleted their incident commands.
- **Q170 - the repair tools' incident commands.** Beside the corpus commands the test VMs use,
  `OutlookAI.RemediationTools` still has `audit`, `refile`, `purge` and `dedupe` from the July 2026
  incident, and `purge` and `dedupe` delete mail. They run on an old copy of the test mailer that has
  drifted: its purge skips the Sync Issues folders the safety rules require. The recommendation
  rested on his confirming that the incident is closed. *"170 rec"*. **Decided: the recommendation,
  (a)**, with that confirmation: the four commands and their code are deleted, and the corpus
  tooling stays. The personal-data clean-up carried it out the same day (`CHANGELOG.md`, Removed).
- **Q171 - copies across languages.** PowerShell restates rules the C# holds - account
  classification, the test tags, the updater's signature check - and the installer and some
  documents repeat constants that an existing check keeps equal. *"171 rec"*. **Decided: the
  recommendation**: (c), C# source files both sides compile, as one file already is, for the Windows
  interop code and the signature check; (a), checked copies, for the installer, the documents and
  the build files.
- **Q172 - the add-in's C# version, and then every project's .NET.** The add-in targets .NET
  Framework 4.8 and compiles as C# 7.3 by default; the server's projects are on .NET 10, and Core
  is built for both. Core's public code works with 7.3. Directions: (a) keep 7.3 during the
  refactor and revisit after, recommended; (b) the latest version; (c) a newer pinned version with
  null checks on. His answer reached past the add-in: *"172 move everything to the latest possible
  .net or .net core version (beware that .net 11 just released)"*. A follow-up went to him, and he
  asked back: *"172 I tought we had a aot bianry with the framework (or at least parts of it)
  included so that we would not have to install a framework on the machines?"* The answer was no:
  the server has been framework-dependent since 2026-08-08, because of the updater's 50 MB download
  cap, which a self-contained server would pass (`McpServer/README.md`). *"172 why is there a 50 MB
  limit? That is silly. Double check this."* It is an arbitrary sanity limit from the bug-fix batch
  of 2026-06-01 (0021ca1), compiled into every installed copy (`Services/UpdateService.cs`). A
  second follow-up went to him, and he answered: *"172 can we go for option c but instead of
  shipping it along and breaking our stupid file size limit we have the installer download it on
  demand?"* **Decided**, all on 2026-11-18: everything that can moves to .NET 11 and C# 15, and the
  VSTO add-in, which cannot run on modern .NET, stays on .NET Framework 4.8 but compiles as C# 15;
  the shipped MCP server runs on .NET 11 with a private copy of the runtime, which the installer
  downloads on demand - Microsoft's official runtime package, checked against its published hash -
  and unpacks into OutlookAI's own per-user folder, so it needs no administrator rights and a silent
  update does it too; and the installer itself stays under the 50 MB cap, which is unchanged.
  Stream U builds it.

#### The licence and CodeQL - Q173, Q214, Q197 to Q199

**Primer.** On 2026-10-01 the maintainer decided to move OutlookAI to the FSL-based licence BrowserAI
carries; it is an open `TODO.md` item. On 2026-10-03 (Q125) he allowed CodeQL in the release
checks, and CodeQL's licence permits it only on code under an OSI-approved open-source licence,
which FSL is not: `Tools/Invoke-CodeQL.ps1` refuses unless `LICENSE` is MIT (`AGENTS.md`,
Dependencies, the third exception). Since Q146 the scan treats every MCP tool's arguments as
untrusted input.

- **Q173 - the licence change rules out CodeQL.** Directions: (a) stay on MIT and keep CodeQL; (b)
  move to FSL and drop CodeQL from the release checks, keeping the .NET security analysers on every
  build and the vulnerable-package check - recommended, if FSL still stands; (c) move to FSL and find
  a free scanner whose licence allows it, which needs research and an exception to the Dependencies
  rule; (d) decide when the move actually happens. His first answer was a question back: *"173 what
  does CodeQL bring us? I'd rather not let something steer my license but I have no clue what it's
  loss will cost us. Why was it added?"* Why it was added is in this log's Q125 record (2026-10-04);
  what it found, in the Q146 record (2026-10-11) and under Q198 below. A follow-up went to him the
  same day, and he answered: *"173 b"*. **Decided: (b)**: OutlookAI moves to the FSL licence, and
  CodeQL leaves the release checks. In its place a build rule keeps the risky calls - file writes,
  the search query, program starts - inside a few vetted wrapper classes that check their input; the
  .NET security analysers on every build and the vulnerable-package check stay. Stream S builds it,
  and the rules it changes in `AGENTS.md` change with it. It supersedes Q197 and Q199, and raised
  Q214.
- **Q214 - from when the FSL licence applies.** A new question, raised by Q173 (b) and answered the
  same day. Every release so far went out under MIT, and what was published under MIT stays MIT for
  whoever has it. Directions: (a) from the commit that changes the licence; (b) from the next
  release; (c) from a fixed date. *"214 a"*. **Decided: (a)**: everything after the licence commit,
  the next release included, is under the FSL, and the release notes say so. Stream S builds it.
- **Q197 - should CodeQL follow an AI's input past the tools themselves. Superseded by Q173 (b).**
  CodeQL loses track of an AI's arguments in two places, so what happens to them after those is not
  scanned: where the work crosses into the separate process that talks to Outlook, through a channel
  CodeQL cannot follow, and at list arguments such as item IDs and attachments. Directions: (a) one
  CodeQL model entry per operation of that process, 27 today, counted by the census that already
  guards the tools; (b) a small custom CodeQL library, which also covers the list arguments; (c)
  leave it, with the gaps written down. Recommended: (a), after Q198 - a trial run with those
  entries found 3 new results, all in `save_attachment`, which would block every release until Q198
  was decided. His line arrived as *"ec"*, most likely "197 rec" with its start lost. With CodeQL
  leaving the release checks there is nothing left to decide, and the line needs no confirming.
- **Q198 - where `save_attachment` may save files.** It saves an attachment into any folder the AI
  names. The sender chooses the file and its name, and the AI, which reads the sender's mail, chooses
  the folder, so a malicious mail could talk an AI into saving its attachment into the Startup
  folder, where it would run at the next sign-in. Whether Outlook's blocking of dangerous attachment
  types stops that save is not measured. *"198 rec"*. **Decided: the recommendation, (a)**: only
  OutlookAI's own download folder, `%LOCALAPPDATA%\OutlookAI\scratch\attachments`, and folders under
  it. An AI can still copy the file elsewhere with its own tools, under their own permission rules.
  It stands without CodeQL, whose scan found the hole.
- **Q199 - how strictly an accepted CodeQL finding is matched. Superseded by Q173 (b).** A release
  passes CodeQL only when every finding is fixed or accepted with a written reason in
  `Tools/codeql-accepted.json`, and an acceptance matches on the rule, the file and the line - so a
  new source of untrusted input reaching the same line is accepted silently, its reason never
  re-checked. The accepted search-query finding already covers 7 sources. *"199 c"*: each acceptance
  would have recorded every source's exact location, computed by the script, over the recommended
  (b), which records only how many sources a finding lists. The acceptance file goes with CodeQL, so
  nothing of it is built.

#### How drafts are written - Q208 to Q211

**Primer.** Q149 (d), 2026-11-17: measure first, then choose between keeping Word for drafts, with
pins only while drafting, and writing them as HTML with no compose window and no pins - HTML only if
its drafts are indistinguishable from today's. The measurement ran that day on the four Outlook test
guests (`Docs/research/q149-draft-text`): no HTML-only draft looked the same as today's, so drafts
keep going through Word, and a window-less Outlook needs a pin for as long as they do - without one,
the compose window's close ended Outlook in 40 of 40 drafts. Q175 to Q179 and Q118's pin clean-up
depend on Q208.

- **Q208 - how Word-based drafting works from now on.** Directions: (A) as approved, a pin only while
  a draft is being written - closing it after each draft ends Outlook, so every draft starts Outlook
  from cold and the compose window flashes every time; (B) as measured, one pin for the whole
  session, with Q118's clean-up so that pins are not left behind, one visible moment per Outlook
  start instead of per draft, and no per-draft activation at all while his Outlook window is open;
  (C) HTML-only after all, which fails his "identical" rule today; (D) B now, then retry HTML-only
  with a third version that copies today's markup, once Q209 fixes replies - about an hour of
  test-machine time; (E) judge HTML-only against what Outlook's own compose window produces instead
  of today's drafts, not measured. *"208 rec"*. **Decided: the recommendation, B**, together with
  Q209's fix. B carries Q118 (a)'s pin clean-up, approved 2026-10-11 and on hold until now.
  **Added 2026-12-28:** the measurement under B was wrong on one point, which nobody knew when he chose. "No per-draft
  activation" rested on adding Outlook's "Message" page to each draft, measured as leaving nothing behind. It leaves a form
  in the draft, and Outlook sends such a mail as plain text with a `winmail.dat`. The check that should have shown it took a
  property it could not read for one that is not there. B itself stands: one visible moment per Outlook start.
- **Q209 - fixing replies and forwards.** A new reply starts with two empty paragraphs above the
  quoted message's header block; today's code writes into the header block itself, so the text and
  the signature end up inside the quoted header - 12 of 12 measured. *"209 rec"*. **Decided: the
  recommendation, (a)**: the text and the signature go into those top paragraphs, with a test that
  the first paragraph has no top border.
- **Q210 - the measurement suite.** The tests that produced Q149's numbers run only when selected on
  their own, so they cost nothing in normal runs. *"210 rec"*. **Decided: the recommendation, (a)**:
  all of it stays in the repository. Results already differ between Office 2021 and 2024, so it will
  be needed again.
- **Q211 - the spacing in drafts.** Today's draft paragraphs use Word's "Normal (Web)" style, with
  5 pt of space above and below. *"211 rec"*. **Decided: the recommendation, (b)**: first measure
  what Outlook's own compose window does with typed text.

#### The Outlook hang of 2026-11-15 - Q174 to Q182

**Primer.** On 2026-11-15 an OutlookAI MCP server on the maintainer's workstation started Outlook
through COM, with no window, while Outlook was closed. About 5 seconds into its start that Outlook
deadlocked - inferred: OutlookAI's connect sequence and the Teams Meeting add-in's start-up call met
on Outlook's main thread - never showed a window, and Outlook would not start for him until the
process was ended 34 minutes later (`Docs/research/outlook-start-hang-2026-11-15.md`). What master
has done since reaches his PC only with a release.

- **Q174 - his installed OutlookAI until his next release.** *"174 a"*. **Decided: (a)**: it stays
  as it is, and the installed MCP server is not disabled. The recommended (c) would also have put the
  prevention (Q175, Q178, Q179) first, so that his next release carries it. Releases stay his call.
- **Q175 - how OutlookAI starts Outlook, or attaches to one that is still starting.** Today it starts
  Outlook with no window (D17, D33) and opens the mailboxes within a second - exactly when the
  deadlock struck. Q150 (a), restarting Outlook on the next call after he closes it, stands.
  Directions: (a) wait for Outlook to settle before opening any mailbox - Outlook at least about 20 s
  old, the add-in's start-up stamp present, its main thread idle - which narrows the race, is
  unproven until measured, and makes cold starts on the test VMs about 20 s slower; (b) (a), plus no
  hidden pin window at connect, which removes two more mailbox-opening calls and depends on how Q208
  decides the pin; (c) start Outlook minimised, as he does, reversing D33; (d) never start Outlook,
  refuse instead, reversing D17 and Q150 (a); (e) only one OutlookAI server at a time may start
  Outlook, and the others wait - eight were running during the hang. *"175 rec"*. **Decided: the
  recommendation**: (a) and (e) now, and (b) once Q208 decides the pin - Q208 is B, above. D33 stays
  unless the measurement shows that only (c) avoids the deadlock.
- **Q176 - noticing an Outlook that starts and never finishes, or stops answering.** Master asks
  Windows whether Outlook's windows are frozen. That would have caught this hang, but not one that
  strikes before Outlook creates its windows, which reads as "starting" forever. *"176 c - we can
  then report back to the calling llm that outlook is stuck and why. Allowing for the user to report
  back to us or ask the llm to fix it."* **Decided: (c)**: a time limit on "starting", about 120 s,
  and a per-user record of the Outlook that OutlookAI started - its process, its start time, which
  server started it, and which start-up step it has been stuck in, since when. With his requirement:
  the calling AI is told that Outlook is stuck and why, so that the user can report it to the
  project or ask the AI to fix it.
- **Q177 - may OutlookAI ever end a hung Outlook.** A deadlocked Outlook ignores Quit and window
  closes; only ending the process helps. OutlookAI never stops Outlook (S7, D17), and the mailbox
  safety rules forbid killing OUTLOOK.EXE. *"177 a - ensure to communicate back the risks of killing
  it when communicating back the hang."* **Decided: (a)**: never; OutlookAI reports the hang clearly,
  and the user ends Outlook in Task Manager. With his requirement: the report of a hang also says
  what ending Outlook that way risks.
- **Q178 - what the agent and the user are told about a hung Outlook.** For a hung Outlook, master
  tells the agent "restarting Outlook fixes it now ... this also clears by itself". For an Outlook
  with no window that is untrue: the user can neither see nor close it, launching Outlook does
  nothing, and a deadlock never clears by itself. *"178 rec"*. **Decided: the recommendation, (e)**:
  different text when Outlook is hung and has no window - the Task Manager steps, and no "clears by
  itself"; health fields for the process, its start time, who started it, whether it ever showed a
  window, frozen since when and which start-up step; a start log under `%LOCALAPPDATA%\OutlookAI`,
  with no mail content, which would have named the stuck call here; and a troubleshooting entry in
  the README.
- **Q179 - only a live request may start Outlook.** After his Outlook was ended, the old version
  started it again for a request abandoned 12 minutes earlier. Master can do the same another way: a
  cancelled request switches off its own hang timer, the process that makes the Outlook calls (the
  COM host) then retries once, and that retry starts Outlook. *"179 rec"*. **Decided: the
  recommendation, (e)**: the hang timer keeps running after a cancel, as the code's own description
  already says it does, and the COM host's retry may only attach to a running Outlook, never start
  one.
- **Q180 - recording how Outlook starts during measurement runs.** The offline test VMs cannot
  reproduce this deadlock - no Exchange mailbox cache, no Teams - but every measurement run there
  cold-starts Outlook many times. *"180 rec"*. **Decided: the recommendation, (b)**: the next
  measurement run there logs every cold start's time to ready, its "alive" verdicts and any hang -
  about 100 data points for nothing.
- **Q181 - reproducing the hang.** Only the Exchange VM has an Exchange mailbox cache, and it runs
  Office 2024; his own Office 2021 runs only on his workstation, where no live test may run (Q116),
  and no test VM has Teams. *"181 d"*. **Decided: (d)**, over the recommended (a) plus (d): no
  reproduction - the prevention and the start log ship, and what follows is watched. No stand-in
  add-in on the Exchange VM making Teams' kind of call.
- **Q182 - the add-in's Claude warm-up.** At every Outlook start the add-in runs a full Claude Code
  session from inside OUTLOOK.EXE to "warm up" the command line: one model request with the prompt
  "-", under the user's global Claude settings, run from `C:\Windows\system32` when a program started
  Outlook. It does not stay warm - it runs and exits - and 747 such sessions were on disk (counted
  2026-11-18; the newest from 2026-11-15). It
  played no part in the hang. *"182 a"*. **Decided: (a)**: the warm-up is removed.

#### The Exchange VM - Q206, Q207, Q212, Q194, Q138

**Primer.** `OutlookAI-Exchange` is the one test VM signed in to Microsoft 365 (Q108 to Q111): the
dedicated test account, its writable hub (Q137), and a real mailbox, a read-only bystander. Runbook
section 4.4a has its runs.

- **Q206 - getting back Office's ability to create items there.** Its Office LTSC 2024 was installed
  on 2026-10-03 and never activated, because no activation server answers it, and its grace ran out
  about 25 days later. Since then Outlook there refuses to create any item through its object model:
  41 tests of the run of 2026-11-17 failed at their first draft or mail, and every read test passed.
  On 2026-10-08, inside the grace, the same tests created and removed their items. The licence is the
  most likely cause, not proven: proving it means creating an item, which only the tested suite may
  do. Directions: (a) reset Office's grace with its own reset tool, `ospprearm.exe` - free, but only a
  limited number of times, its licence terms to be checked, and the cheapest proof of the cause; (b)
  install Microsoft 365 Apps there, activated by the test account's own licence if the tenant has one
  for it - a licensed component, so an exception to the Dependencies rule; the question added that it
  would let real roaming signatures be measured, which LTSC could not, but Q194's second R3 run has
  since shown LTSC 2024 roaming; (c) activate the current Office with
  a volume key, MAK or KMS - a licence key; (d) only the tests that write nothing, until one of these
  lands. Recommended: (a) once, to prove the cause, then (b) if the test account has a Microsoft 365
  Apps licence, else (d). *"206 a with fallback to b with fallback to reporting to me for spla mak
  keys"*. **Decided:** (a) first; if the reset does not bring item creation back, (b); and if (b) is
  not possible, an agent reports to him, and he supplies a volume key (a SPLA MAK). `AGENTS.md`
  (Dependencies, the second exception) carries the fallbacks. Until one of them works, the VM runs
  only the tests that write nothing, as it has since 2026-11-17.
- **Q207 - a mailbox shown twice makes `outlook_health` report "degraded".** The test account's
  mailbox is in the VM's Outlook twice: as its own cached mailbox, which Windows Search indexes, and
  as an online-only entry Exchange added automatically because the bystander mailbox has Full Access
  to it, which is never indexed. So `outlook_health` reports "degraded" - a mailbox with nothing in
  the index, and searches falling back to a slower 7-day sweep - which is true of that entry and
  misleading, because the mailbox is fully indexed through its cached entry. Both entries carry the
  same internal ID. Any user whose account has full access to another mailbox in the same profile
  gets this, and the health test fails on the VM because of it. Directions: (a) switch the automatic
  adding off in Microsoft 365, or remove the Full Access - his tenant's administrator, a colleague -
  which also rules that entry out as a stand-in delegate mailbox in tests; (b) in the product,
  `outlook_health` and search recognise an entry with the same ID as an indexed mailbox as that
  mailbox: health calls it a second view of an indexed mailbox, not a degradation, and a search
  covers it once, through the indexed entry, instead of also sweeping the same mail live; (c) in the
  tests only, the health test accepts "degraded" exactly when every unindexed entry is such a second
  view; (d) leave the test failing there, or exclude it. Recommended: (b), and (c) meanwhile if (b)
  has to wait. *"207 b"*. **Decided: (b).** The stopgap (c) was not part of his answer. Stream K
  builds (b) together with the decision that follows.
- **Decided on his behalf, 2026-11-18: one mailbox, one store ID** - under his answer to Q131 and
  Q132, *"what you think is the most stable"*. Run 6 on the VM (runbook section 4.4a) found the
  duplicate breaking folder IDs too: the test account's `store_id` named both entries, so
  `list_folders` listed both folder trees, 74 folders, and `find_folder` found two Inboxes - a defect
  under Q131 and Q132 whatever Q207 decided. **Decided:** a mailbox that appears as two store
  entries - its cached store and an automapped online entry - gets one store ID and one folder tree,
  resolved through its cached (indexed) entry, and no ID resolves to two stores. Stream K builds it,
  with Q207 (b).
- **Q212 - may a folder search on an Exchange mailbox start Outlook while it is closed.** For a local
  mail file the search index finds a folder by its ID without Outlook; for Exchange it cannot
  (measured, runbook section 4.4a), so only Outlook can find the folder. As built, OutlookAI starts
  Outlook without a window to answer, as it does for other tools under D17 and Q150 (a), and refuses
  only when Outlook does not respond. Q132 could be read as "always refuse while Outlook is closed",
  and a start from closed is what preceded the 2026-11-15 hang. *"212 rec"*. **Decided: the
  recommendation, (a)**, as built: start Outlook, answer correctly, and refuse only when Outlook does
  not respond. Q175's start protections apply to it too.
- **Q194 - the roaming-signature test with Office's online features on.** R3's first run, on
  2026-11-17, made a test signature the test account's default in Outlook on the web and watched
  whether the VM's Outlook, Office LTSC 2024, picked it up. It never did - not after 1 minute, 15
  minutes or an hour, nor after an Outlook restart - and no local copy appeared; the signature was
  deleted afterwards, and no real mailbox's signatures were touched. Two things could have hidden
  roaming: the testbed's policy switching Office's online features off, and File > Options greyed
  out there (probably the expired activation, Q206), so that "store my settings in the cloud" could
  not be checked.
  *"194 rec"*. **Decided: the recommendation, (b)**: R3 runs again with the four policy values
  removed - a change to that VM's registry only, undone by the checkpoint R3 restores anyway. While
  it lasts, Office there talks more to Microsoft's online services. **The second run, stream E2's on
  2026-11-18:** with the four connected-experience policy values removed, Office LTSC 2024 roamed the
  test signature from Outlook on the web. It arrived about 3 minutes after it was saved, became the
  account's default for new mail, and was still there after an hour and after a restart; its local
  copy was named `<name> (<address>)`. With the policy values in place nothing arrived in 8 minutes,
  and Options no longer offered the cloud-settings option at all. So the policy, not the expired
  grace, kept roaming away on 2026-11-17.
- **Q138 - the one old test message in the bystander mailbox's Sent Items.** It is left from the
  years the live tests ran on his workstation: `[OutlookAI-McpTest] d3994a2ad25309442 d39 move seed`,
  sent 2026-07-26 03:46, and a read-only scan found it the only tagged item in either mailbox on the
  VM. Under Q138 (c) (2026-10-11) a tested helper deletes exactly this item - its item ID and its
  test tag both matched - then removes it from Deleted Items, but only after he confirms.
  *"138 rec"*. **Decided: the recommendation, (a)**: delete it - his confirmation, given on the item
  as the question described it, by its subject and the time it was sent. The deletion is a write, so
  it waits until Q206 gives Office there back the ability to change items.

#### Signatures - Q200 to Q205

**Primer.** Q147 and Q152 to Q162 (2026-11-17) shaped how OutlookAI handles signatures, and
building it raised these six (this log, "Q147 carried out", 2026-11-17).

- **Q200 - finding out what Outlook does when an administrator forces a signature.** Q156 allows
  another signature, or none, under a forced default only if Outlook allows it; until that is
  measured, OutlookAI refuses both. The test machines run without administrator rights, so they
  cannot set such a policy today. *"200 a"*. **Decided: (a)**: a runner step sets the policy as
  administrator before Outlook starts, and the VM's checkpoint undoes it afterwards; a live test then
  checks what Outlook inserts. It uses the kind of new-mail window that crashed Outlook on
  2026-10-04, so it runs with crash dumps on. It answers Q201 too.
- **Q201 - where a default signature set in Outlook's own mail settings ranks.** Besides an
  administrator's policy, Outlook's general mail settings can name a default signature, and the
  sources disagree on whether Outlook puts it above or below an account's own default. Directions:
  (a) above the account's default, as built - default changes refused, a per-message choice
  allowed; (b) below it; (c) ignore it; (d) show it, but act as in (b). Recommended: (a) until Q200
  measures it, then follow the measurement. *"201 meassure it"*. **Decided:** measure it, with
  Q200 (a)'s runner step; (a), as built, stays until the measurement is in, and the measurement then
  decides.
- **Q202 - reading signatures stored in the mailbox itself.** Microsoft 365 can keep signatures
  inside the mailbox ("roaming"); OutlookAI uses Outlook's local copies and detects roaming (Q152).
  When it was asked, R3's first run (Q194, above) had found nothing arriving on Office LTSC 2024, and
  no hidden local copy. *"202 rec"*. **Decided: the recommendation, (a)**: the mailbox is never read,
  as built - not through Outlook's hidden local copy, whose format is undocumented, and not through
  Outlook on the web's private interface. R3's second run bears it out: once the testbed's policy
  values were removed, Outlook brought the signature down by itself, as a local copy named
  `<name> (<address>)`, so OutlookAI never needs the hidden folder.
- **Q203 - a named signature on a reply from a shared or delegate mailbox.** Q160 said no signature
  there for now, and the result says so. As built, no default goes in, but a signature the AI names
  explicitly does. *"203 rec"*. **Decided: the recommendation**: (a), as built, now; then (d) - once
  the shared test mailbox (Q109) exists, measure what Outlook does there and match it. (d) was done
  on 2026-12-29 without that mailbox: Outlook puts in the own signature of the account it answers
  with, and OutlookAI now does too (runbook section 4.21).
- **Q204 - how far an administrator's "no signatures" policy stops signature editing.** What is
  built is stricter than Q156 asked: while policy disables signatures, every signature change
  through OutlookAI is refused, and a signature the policy forces cannot be deleted. *"204 a"*.
  **Decided: (a)**, as built: Outlook's own signature editor is closed under that policy too, and
  deleting a forced signature would leave the forced default naming nothing.
- **Q205 - updating one format of a signature.** Each signature has three files: HTML, Rich Text and
  plain text. As built, an update writes only the formats it is given, and the answer names the
  formats it left unchanged - nothing is converted, but the formats can disagree until the AI sends
  the others. *"205 d"*. **Decided: (d)**, over the recommended (a): an update is refused unless it
  sends every format the signature already has.

#### Personal data and the leaked signing key - Q196, Q213, Q183

- **Q196 - committing the personal-data check's fingerprints.** The check, on the personal-data
  branch, finds the maintainer's identifiers, and third parties', without storing the values: it
  stores salted fingerprints (hashes) of them in a committed file. The salt is public, so anyone can
  test guesses against them - the agent recovered his computer name from 1,000 guesses, a million
  take 2 seconds, and word lists of Dutch words, first names or .nl domains would expose the third
  parties' values the same way. *"196 c"*. **Decided: the recommendation, (c)**: no fingerprint is
  committed; the build-VM runner copies the private list from his workstation into each run - the VM
  has no internet and is reset after every run. Nothing guessable is published, and the build VM
  keeps checking every commit. The personal-data clean-up built it, with its rule in `AGENTS.md`
  (Personal data); the next entry records it too.
- **Q213 - silent updates and the leaked certificate in a user's Trusted Root store.** Windows makes
  the user confirm every removal from their own Trusted Root store, with No as the default answer.
  The installer explains and asks on an interactive install or uninstall; auto-updates run silently
  right after Outlook closes, so they cannot ask without surprising the user. Only machines where
  someone added the leaked certificate to Trusted Root by hand are affected - no release ever did
  that. Measured on a test VM (runbook section 4.8): every removal asked, 13 of 13, even with the
  removal tool hidden, and an unanswered question still waited after 120 s; deleting the
  certificate's registry key directly skips the question, but Windows keeps its record of the
  certificate as one the user confirmed, so writing the key back trusts it again with no question.
  Directions: (a) skip it on silent runs, and the next interactive install or uninstall asks - as
  built, on master since 632dd42; (b) delete the registry key silently; (c) ask without waiting; (d)
  the add-in explains and asks at the next Outlook start; (e) (a), plus a line in the release notes
  on how to check for the certificate and remove it - recommended. *"213 a only"*. **Decided: (a)
  only**, as built: no release-notes line, and no question from the add-in. A machine that only
  auto-updates keeps trusting the leaked root until an interactive install or uninstall.
- **Q183 - the GitHub Support request to purge the old commits that hold the leaked signing key.**
  Not a decision but an action: he chose (a), "send it for me", on 2026-11-17 (the next entry), and
  the request went to GitHub Support on 2026-11-18 as ticket #5020876, signed in as the repository
  owner. A second request follows the personal-data history rewrite.

#### The test VMs - Q195

- **Q195 - how much of his PC's processing power the test VMs may take.** He had asked for as much
  parallel work as possible, extra VMs included (2026-11-17). Memory is fine - 35 to 64 GB stays
  free - but the processors are not: with everything running at once his own work slows down, and
  each test run takes twice as long, so going wider gains less than it looks. *"195 rec"*.
  **Decided: the recommendation, (e)**: a load check - a new run starts only while the PC's
  processors are below about 70 % busy, and otherwise waits - plus a pause switch he can flip when
  he needs the PC: running test VMs finish their run, and no new one starts until he flips it back.
  The rule this brings to `AGENTS.md` (Test VMs stay saved unless in use) comes with the stream that
  builds it.

### 2026-11-18 - the folder-ID follow-ups carried out (stream K), decision 207 (b) with them

**Primer.** Folders and stores addressed by ID (Q131-Q136, the entry below) left four follow-ups open, and
the Exchange VM's first read-only run of them (runbook 4.4a, run 6) found three more. Each was decided
before it was built - under the maintainer's Q131/Q132 delegation, "what you think is the most stable",
or by him (207). What was measured on the way is in `Docs/live-tier-on-the-vm.md` section 4.9.

- **The stale copy of a rebuilt .ost in an UNSCOPED search: (a) and (b) together.** Where another index
  store of a store's name is tied to it by its hash, the untied one is the stale copy and is left out, and
  the advice says so (`index.storeCopiesLeftOut`); where none is tied, nothing is left out and the copies
  are reported (`index.storeCopiesSearched`); `outlook_health` lists them per store (`storeCopies`).
- **The index-hit locator and two folders that share a path: (a).** The path fallback tries every folder at
  the path, not only the first (`Core/Com/FolderPathCandidates.cs`).
- **Store IDs for an Exchange store Outlook does not cache: (b).** Every store's top folder is read once per
  store-list refresh, so every store gets the 28-character S ID. Measured first, read-only: 2.2-3.0 ms for
  the automapped online entry's top folder on the Exchange VM, 2.1-3.5 ms for the cached stores'.
- **`read`'s `folder`: (a).** The folder's names joined by `/`, as every other tool prints a folder.
- **One store ID named two stores (run 6).** Decided under the delegation: an ID never resolves to two stores
  or two folders; a mailbox that appears as two store entries is listed and resolved once, through its
  cached (indexed) entry (`Core/Com/StoreTwins.cs`). Measured: the two entries share their `StoreID` byte for
  byte and their top folders' provider UID, and a folder ID opens in the cached entry whatever `StoreID` is
  passed beside it.
- **Decision 207 (b), by the maintainer.** `outlook_health` calls the other entry a second view of an indexed
  mailbox (`matchedBy: "secondView"`), not a degradation; search covers the mailbox once, through the indexed
  entry, without sweeping the same mail live through the second one. An online-only store with no cached
  twin keeps its own S ID.
- **An Exchange folder ID no folder has was answered (run 6).** Refused now. Measured: in cached mode
  `GetFolderFromID` opens such an ID - with or without a `StoreID`, in the cached entry, not the online one -
  as an empty stand-in whose every MAPI property is `MAPI_E_NOT_FOUND`; described, it read as the top of the
  store. A folder without a record key is no folder.
- **The thread test that could not open its index member (run 6).** Within existing decisions (gap B3, Q98
  (f)): the member was a holiday appointment, which has no ReceivedTime; the index files its creation time,
  so the locator matches an item without a ReceivedTime on its CreationTime, and the nearest candidate in
  time wins - the holidays of one name were created tenths of a second apart.
- **Decision 212 (a), by the maintainer:** with Outlook closed, a folder search on an Exchange mailbox may
  start Outlook, as built.

Decided on the maintainer's behalf while building it: another store of the profile that is tied to nothing
and could be filed under the copies' name keeps them in an unscoped search, since they might be its own;
copies an unscoped search reads are a health problem, copies it leaves out advice; a second view's row in
`outlook_health` takes the kept entry's `inLocalIndex`, and `list_accounts` names the mailbox a second view
shows (`secondViewOf`); the kept entry of two is the one Outlook keeps locally, then one that is not a
delegate's entry, then the first in the profile's order; the namesake walk runs only after the folder
`Folders[name]` gives failed, so an ordinary hit pays nothing for it, and it also reaches a folder whose
name holds `/`; and the top folder of an Exchange store Outlook does not cache is not asked for while Outlook
says it is offline or disconnected, so such a store keeps its T ID then. Not measured: a cold read of an online
store's top folder in a headless Outlook (the Exchange VM's Outlook is windowed, and its folder pane holds every
top folder open), and what that read costs while the server is unreachable - three seconds after the VM
resumed, with Outlook not yet reconnected, it took 2.3 ms, while a lookup of an ID no folder has waited 26 s.

### 2026-11-17 - the maintainer's answers to Q183 to Q193: personal data in the public history

**What this is.** Questions asked and answered in conversation on 2026-11-17, after a read-only
audit of everything this public repository has ever published: the 923 commits of master, the 198
commits GitHub still serves by ID from the history rewrites of 2026-03-24 and 2026-08-24, every
blob, message and author field, and the GitHub side - releases, Actions runs, the activity feed.
The audit, with the values, stays in `.work\history-audit-2026-11\` of the maintainer's checkout;
this record holds none of them, and nor may any other committed file (Q190 (c)). Words in quotes
are the maintainer's; "rec" took the recommendation he had been given, spelled out below. In chat
these are numbered 183 to 193 (Q192).

**Primer.** The audit found two credentials, both only in the 198 left-over commits: the
code-signing key of releases v1.0.0.1 to v2.3.1.111, which opens with no password, and an old
test-VM password, changed since. In master it found personal data, most of it written by agents
into documents, tests, TODO items and commit messages: a third party's shared mailbox, its mail
domain and its use for the tests; a delegate's full name beside an incident in that person's
mailbox; a colleague's first name; one possibly real mail subject; and the maintainer's own e-mail
in file contents, his Windows user name, his computer name and facts about his mailboxes.

- **Q183 - the left-over commits, now.** *"183 a - send it for me."* **Decided: (a)**: GitHub Support
  is asked to purge the 198 commits and their cached pages. GitHub takes such a request only through
  its support form, from the repository owner's account; it is being sent from his account on
  2026-11-17. Not chosen: making the repository private first (installed copies could not update,
  and the CodeQL licence of Q125 needs a public repository), deleting and re-creating it (that loses
  issue #1, the release dates and the download counts), and waiting for the rewrite.
- **Q184 - the old signing key.** *"184 a"*. **Decided: (a)**, treat it as compromised: it was
  deleted from his certificate store and put on Windows' untrusted list for his user, both on
  2026-11-17. Q193 replaced the half that concerned the installer.
- **Q185 - what comes out.** *"185 b"*. **Decided: (b)**: the third parties' data - the
  organisation's shared mailbox, its domain, its local part and display name, the planned test
  mailbox, the delegate's name and the incident line, the colleague's first name and the possibly
  real subject - and his own machine and mailbox details: his e-mail in file contents, his Windows
  user name, his computer name, the facts about his mailboxes, and his name outside LICENSE. It comes
  out of every commit since it first appeared; the audit counted 764 of the 923 commits and 3
  release tags. The upstream author's MIT attribution and his own already-public data stay.
- **Q186 - his name and e-mail as author.** *"186 a"*. **Decided: (a)**: both stay as author and
  committer, and his name stays in LICENSE. That drops Q190 (d), GitHub's setting that blocks a push
  exposing his e-mail: it would block his own pushes.
- **Q187 - the tool.** *"187 a"*. **Decided: (a)**: `git filter-repo`, under a written one-off
  exception, now in `AGENTS.md` (Dependencies). Not chosen: `git filter-branch`, which git's own
  documentation warns against; git's export and import with a transformer of our own; BFG.
- **Q188 - tags and releases.** *"188 a - we will provide a new install and update after this all
  anyway. the updater of existing installations needs to keep working however."* **Decided: (a)**:
  the rewritten tags replace the old ones under the same names; the releases and their installers
  stay. Checked the same day: every release with an updater, v1.1.0.61 onwards, asks GitHub for the
  latest release by owner and repository name, reads its tag name and downloads the asset named
  after it, and none reads a commit ID. GitHub's API orders releases by the date of the tagged
  commit, which the rewrite keeps.
- **Q189 - where tests get the real values.** *"189 rec"*. **Decided: (a) + (b), with (d) as a
  cross-check**: tests and self-tests use placeholders; live and testbed runs read the Exchange VM's
  mailbox from the gitignored live-test settings file and check it against the guest's Outlook at
  run time; `Testbed/testbed.json` holds a placeholder; `AGENTS.md` says "the Exchange VM's
  mailbox". Until that is done, the baseline in `Tools/Checks/personal-data.json` counts what HEAD
  still holds.
- **Q190 - keeping it out.** *"190 rec"*. **Decided: (a) + (b) + (c) + (e)**, built the same day:
  (a) `Tools/Checks/check-personal-data.ps1`, the fifth guard, which the release runs and whose
  self-test runs on the build VM. It matched the identifiers by their salted SHA-256, committed in
  `Tools/Checks/personal-data.json` - until Q196 (c) kept them in the private list only - plus
  generic shapes: e-mail addresses outside
  the reserved domains, profile paths with a real-looking user name, private keys, key files,
  Windows default computer names, and the names of the machine it runs on. (b) Git hooks -
  pre-commit, commit-msg and pre-push - installed by `Tools/Install-GitHooks.ps1` into the main
  repository's `.git/hooks`, which every worktree shares; they also read the private list of real
  values, `.work/personal-data/identifiers.json` in the maintainer's checkout. (c) The rule in
  `AGENTS.md` (Personal data): placeholders only, in every tracked file, commit message, TODO item
  and release note. (e) `*.p12`, `*.snk`, `*.pem` and `*.key` in `.gitignore`, beside `*.pfx`.
- **Q191 - when.** *"191 rec"*. **Decided: (d), then (a)**: the purge of Q183 now; the content
  rewrite at a quiet point - the in-flight branches landed, work frozen, the rewrite, its proof,
  the force-push, every clone made again - followed by one commit that repoints the commit IDs
  cited in tracked files, from filter-repo's commit map.
- **Q192 - question numbers.** The maintainer asked for numbers without the "Q" everywhere; asked how
  far that should reach, *"a"*. **Decided: (a)**: in chat a question is "183"; the repository keeps
  "Q183", because a bare number cannot be searched - it also matches every count, version and date.
- **Q193 - the installer half of Q184.** Putting the old certificate on users' untrusted lists needs
  the installer to carry a copy, and the certificate's subject names his computer and his user -
  details Q185 removes. *"b"*. **Decided: (b)**: the next installer removes the old certificate from
  every trust store by its thumbprint, `E205060633DD7062D4F90033130542948A69D068`, and ships no copy;
  the untrusted-list entry stays on his own PC, where it is done.
- **Q196 - the committed hashes, 2026-11-18.** Q190 (a) committed the salted SHA-256 of each
  identifier so that the build VM could check without the values. A short value's hash is found
  again by hashing a dictionary: the computer name came back from its thousand candidates at once.
  **Decided: (c)**: commit no fingerprints. The private list is the only place the identifiers
  are; the build-VM runner copies it into each run, onto a VM that has no internet and is reverted
  after every run, and never fetches it back; a run without it says so in its summary.
  `Tools/Checks/personal-data.json` keeps the baseline alone, and the guard refuses it if it carries
  an identifier or a hash. The hooks and a release read the list where it lies.

### 2026-11-17 - Q131-Q136 carried out: folders and stores addressed by ID

The answers, with their primers, are in the next entry ("Folders and stores by id"). What was built
on them (`McpServer/README.md` load-bearing fact 18):

- **Q131 (b), the ID format:** the folder's whole entry id, re-encoded shorter with a check character -
  `Core/Mapi/OutlookIds.cs`: a kind letter, Crockford base32 without the constant bytes, and a GF(32) check
  that refuses every single wrong character and every swap of two characters fewer than 31 apart. 34
  characters for a folder in a data file, 66 for an Exchange folder. Nothing stored, no table.
- **Q132 (i), one folder while Outlook is closed:** found through the index by `System.ProviderItemID` for a
  data file's folder. Exchange measured by stream A on `OutlookAI-Exchange` (2026-11-17): the route does not
  work there - the row's id is the .ost's own node id, not in the 46-byte folder id, and it changes on an
  .ost rebuild - so such a search is refused with that reason. No learned maps.
- **Q133 (i), stores:** a 28-character `store_id` (`S` and the provider UID every entry id in the store
  carries), or `T` and the store's own entry id where the root was not read; display names beside it.
- **Q134 (i):** `create_folder(parent_id, name)`, a `/` part of the name; `move_mail` creates nothing.
- **Q135 (i):** a clean break: names and paths are refused with a pointer to `find_folder`, and the retired
  arguments by a call-tool filter, since the SDK would otherwise ignore them.
- **Q136 (ii):** `find_folder(name)`, read-only, candidates only.

Decided on the maintainer's behalf while building it: the target of `move_mail` is checked once, before
any item, so a refused folder refuses the whole call; a store whose name several index stores carry is
refused when nothing ties it by hash (stream A's stale-.ost finding); a folder whose path a namesake
shares is reported (`scope.pathShared`), not refused; a data file's folder ID is looked up in the index
first even while Outlook runs, so a search goes where the index files the folder now; an Exchange
folder ID is resolved through Outlook, which is started for it as for the search's sweep (D17), and
refused only when Outlook does not answer; `find_folder` carries the read-only tool annotations
`audit_log` carries, and `create_folder`, like every other write tool, none. Open follow-ups are in
`TODO.md`.

### 2026-11-17, autonomous - Q147 carried out: the signature model, its edits and its refusals

**Primer.** The maintainer decided the shape (Q147 (a)+(b), Q152 (a), Q153, Q155 (c), Q156, Q157 (a),
Q159, Q160; the add-in's language pick, Q158 + Q162 (b), later). Carrying it out took the choices below
on his behalf. The read model, the edits and the draft decision live in `McpServer/OutlookAI.Core/Services/`
(`SignatureEnvironment`, `SignatureManager`, `SignatureSelection`, `SignatureRtf`, `SignatureHtml`,
`SignatureText`, `SignatureListing`); `McpServer/README.md` describes them.

**1. Reading one signature in full.** *Options:* (a) a `name` argument on `list_signatures`; (b) a new
`get_signature` tool; (c) a `read` action on `manage_signature`. **Decided: (a)** - the tool count stays
22, and the read stays on the tool classified read-only; (c) would put a read behind a write tool's
gates. **Undo:** a tool and its pins.

**2. Editing the RTF rendition without shipping its pictures through the agent.** Outlook's RTF embeds
every picture as hex, often twice (a PNG and a WMF fallback). *Options:* (a) show each picture as a
`[[picture:N]]` token and put the original back byte for byte wherever the token stays, with
`[[picture-file:<file>]]` for a new PNG or JPEG; (b) return and accept the full hex; (c) RTF edits by
find-and-replace only. **Decided: (a)**, with (c) as well: a 50 KB logo is 100 KB of hex for nothing,
and (c) alone cannot add or remove a picture. **Undo:** `SignatureRtf.Elide`/`Expand`.

**3. A text edit that formatting splits.** *Options:* (a) refuse the whole call and say to send that
rendition edited; (b) replace across the formatting, dropping it; (c) skip that rendition silently.
**Decided: (a)** - (b) changes formatting nobody asked to change, (c) leaves the renditions saying
different things. **Undo:** `ReplaceText`'s split branch.

**4. What the policy refusals cover (Q156).** *Options:* (a) under `DisableSignatures`, no
`manage_signature` write at all, and a policy-forced signature cannot be deleted; (b) refuse only
default changes, as Q156 names. **Decided: (a)** - Outlook's own signature editor is closed under that
policy, and deleting a forced signature leaves Outlook's forced default naming nothing. **Undo:** two
refusals in `SignatureManager.Manage`.

**5. A default deployed in Outlook's own settings (`Common\MailSettings` `NewSignature`/`ReplySignature`,
not a policy).** Its effect is disputed in the sources (research section 2). *Options:* (a) every
account's default, above the account's own, default changes refused, the per-message choice free;
(b) below the account's own; (c) ignored. **Decided: (a)**, the research's precedence model, until G2's
live test (`LiveSignatureSettingsTests.G2_...`) records what Outlook's own signature editor reports. Its
first run (2026-11-17, OAI-UNINDEXED) could not tell: Outlook's signature settings reported no default
with the deployed one or without it, written while Outlook ran; `TODO.md` holds the measurement.
**Undo:** `SignaturePolicy.Read`'s preference source.

**6. Roaming on perpetual Office (Q152 (a)), after stream A's R1 (Office LTSC 2024 showed no sign of
roaming) and the coordinator's instruction to keep the detection generic.** *Options:* (a) off unless
Outlook's own `Name (address)` copies of an Exchange account are on the computer, then evident for
those accounts; (b) treated as possible, as first built; (c) off. **Decided: (a)** - right whichever
way R3 comes out, and it leaves the testbed's LTSC 2024 and the maintainer's LTSC 2021 their local
defaults. Microsoft 365 Apps 2303+ stays possible on Microsoft's word. **Undo:** `SignatureRoaming.Decide`.
R3 came out on 2026-11-18, in its second run (Q194, in the 2026-11-18 entry): Office LTSC 2024 roams
once the testbed's connected-experience policy values are removed, and the rule held both ways - the
roaming copy is named `<name> (<address>)`, and with the policy values in place no such copy came.

**7. A named signature on a reply from a delegate or shared mailbox (Q160).** *Options:* (a) a
signature of this computer goes in, no default does; (b) refuse any signature there. **Decided: (a)** -
Q160's "no signature for now" read as the default; the agent's explicit choice is honoured and the
result says which went in. **Undo:** the delegate branch of `SignatureSelector`.

**8. A chosen signature that fails to go in.** Since the crash fix nothing else puts one in, and a
second inspector on the same item is the shape that wedged Outlook (`ReviseHeldDocument`). *Options:*
(a) report it - the draft has no signature, and `update_draft` with the same signature retries; (b)
retry with the account default in a second inspector. **Decided: (a).** **Undo:** none needed.

**9. Smaller ones.** `"none"` is reserved, so `manage_signature` refuses a signature of that name.
`clear_default` takes the name of the default it clears, so nothing is cleared by mistake. An Exchange
account added under an alias is matched by `Account.DisplayName` against its entry's `Account Name`. The
server instructions' budget is 480 characters, up from 400, for the one signature sentence Q157 asked
for. The add-in's signature button reads the folder through the one linked rule
(`Services/SignatureFolderLocation.cs`) - the add-in otherwise unchanged, as Q158 asks - because the
folder defect was named in all three places. **Undo:** each is one change.

**10. What the add-in's own pick will call (Q158 + Q162, built later).** *Options:* (a) the code the
server decides with, as it stands in Core; (b) a separate facade for the add-in. **Decided: (a)** -
one copy (Q154), and the server exercises it on every draft: `SignatureEnvironment.ReadCurrent()` for
the folder, profiles, policy and roaming; `SignatureSelector.Candidates(environment, account,
runningProfile)` for the signatures that account may use, with excerpts to judge the language by, its
effective defaults, and whether policy disables or forces them; `SignatureSelector.Decide(...)` for
the default and the reason. The add-in keeps one thing for itself: whether the signature in the open
draft was put there by a person. **Undo:** nothing is built on it yet.

### 2026-10-11 and 2026-11-17 - the maintainer's answers to Q118, Q131 to Q136, Q138 to Q140, Q142 to Q147 and Q149 to Q162

**What this is.** These questions were asked and answered in conversation, not in this file, and
none was recorded in the repository until now: answers of 2026-10-11, in two messages, and of
2026-11-17. Words in quotes are the maintainer's. Where he answered "your recommendation" or
"whatever you think is best", the recommendation he had been given was taken, and it is spelled out.
The research behind several answers is in `.work\research-2026-10-11\` (q118-tray, q145-admin,
q147-signatures, q149-pins, q149-wordeditor) and the duplicated-code survey in
`.work\dup-survey-2026-11\`, both in the maintainer's checkout. `.work` is gitignored, so neither is
in a clone; what the decisions rest on is restated here. The survey's questions, Q163 to Q172, were
answered on 2026-11-18 (the 2026-11-18 entry).

#### Folders and stores by id - Q131 to Q136, 2026-10-11

**Primer.** On 2026-10-03 the maintainer decided that tools address a folder only by a unique id,
its name kept for display (Q114), and asked whether a search of one folder can be answered from the
search index alone while Outlook is closed (Q115). `Docs/live-tier-on-the-vm.md` section 8 item 31
measured it: a local mail file's folder id is its 24-byte EntryID, which survives a rename, a move
within its store, a soft delete and restarts, and the index keeps every row's node id, so the id
finds the folder's index scope with no Outlook call, in 59 to 114 ms. Exchange's 46-byte ids were
not measured. Q131 to Q136 asked what the id looks like and how the tools change around it.

- **Q131 - the id's form.** *"what you think is the most stable"*. **Decided: (b)**, the folder's
  full EntryID, re-encoded shorter, with a check character, and nothing stored. It is stateless: no
  table to go stale, the same id in every session and process, and usable while Outlook is closed.
  About 34 characters for a local mail file's folder and 66 for an Exchange one.
- **Q132 - searching one folder while Outlook is closed.** *"what you think is the most stable"*.
  **Decided: (i)**: the Windows Search index resolves the folder id - measured for local mail files,
  correct after renames and moves, about 0.1 s. Exchange takes the same route once it is measured on
  the Exchange VM; until then OutlookAI refuses such a search with a clear message. No learned map
  from ids to paths.
- **Q133 - addressing a store.** *"i + display names for reading along as a human"*. **Decided:** a
  store is addressed by a `store_id`, with display names shown beside it for a person reading along.
- **Q134 - making a folder.** *"i"*. **Decided:** a separate `create_folder(parent_id, name)`, in
  which a `/` is part of the name; `move_mail` no longer creates folders.
- **Q135 - folder paths in existing calls.** *"i"*. **Decided:** a clean break in one release: path
  input is refused, with a pointer to `find_folder`.
- **Q136 - finding a folder by name.** *"ii"*. **Decided:** a read-only `find_folder(name)` that
  returns candidates and never acts.

Together they make `TODO.md`'s item on a folder whose name holds `/` moot: such a folder is reached
by its id, and created with the `/` in its name.

#### The Exchange VM - Q138 to Q140, Q161

`OutlookAI-Exchange` holds one real Microsoft 365 mailbox (Q108) and stays read-only for tests until
the maintainer approves the Phase 2 write-safety design (`Docs/live-tier-on-the-vm.md` section 4.4).

- **Q138 - the old tagged item in that mailbox's Sent Items, 2026-10-11.** The VM's read-only count
  found one item carrying `[OutlookAI-McpTest]` there, left from the years the live tests ran on the
  workstation; it fails `T2/LiveExchangeHubArtifactTests` on every run until it is gone. *"c"*.
  **Decided:** a one-off, TESTED helper deletes it, only after the maintainer has confirmed its
  EntryID, selecting by EntryID allowlist AND ordinal tag match. It is the only write that mailbox
  ever gets.
- **Q139 - Outlook's "a program is trying to access" prompt, 2026-10-11.** Outlook's Object Model
  Guard stalls a run with it whenever Defender's signatures are stale, and
  `Invoke-ExchangeSignIn.ps1 -Mode Preflight` updates them before every run. The offline guests also
  carry Q80's auto-approve policy, which on this online VM would let any process read addresses
  without a prompt. *"a"*. **Decided:** keep only the signature-update preflight; no auto-approve
  policy.
- **Q140 - the add-in on the Exchange VM, 2026-10-11.** Not installed, because Phase 1 needed no
  write to the profile's configuration; `T2/LiveHealthTests` and the `AddInRegistry` tests need it.
  *"b"*. **Decided:** install the OutlookAI add-in there. Under Q145 (a) below, the settings it
  manages are written at user level, never as policies.
- **Q161 - signing in to Outlook on the web there, 2026-11-17.** Measuring roaming signatures (Q147
  (b), below) takes a test signature kept in the mailbox itself, which Outlook on the web makes; a
  browser sign-in on the VM is a route Q111 does not cover. *"c"*. **Decided:** an agent may sign in
  to Outlook on the web on the Exchange VM, to measure roaming signatures. The agent that runs the
  Exchange VM writes the amendment to Q111 in `AGENTS.md`, with its conditions.

#### Cached Mode settings without administrator rights - Q142, Q143, Q145, Q151

**Primer.** OutlookAI keeps five of Outlook's Cached Mode settings so that the mail an agent
searches is offline and indexed: how much mail is kept offline (a months value and a days value),
whether shared and delegate folders are cached (two values), and whether shared mailboxes follow
the offline period. It writes them as Outlook POLICIES, under `HKCU\Software\Policies`, which
Windows normally lets a user read but not write; since Q128 (2026-10-03) OutlookAI Settings shows
them and writes the ones the user cannot through an elevated helper, `OutlookAI.PolicyWriter.exe`,
behind one UAC prompt. Q145 asked whether that helper may run from the per-user install folder,
where any process of the user can replace it before the prompt; Q142, whether a standard user
approving the prompt with an administrator's password works - never tested.

- **Q142 and Q145 - why administrator rights at all; asked 2026-10-11, decided 2026-11-17.** On
  2026-10-11: *"Why do we even need admin for all these user level settings?"* The research's
  answer: only because the values were written as policies. Each has a user-level home Outlook
  honours: the offline period and the "Download shared folders" box are kept per account in the
  user's own Outlook profile, where Account Settings changes them; the shared-mailbox switch has a
  documented value under the user's own Cached Mode key; and the two shared-folder switches are on
  by default. On 2026-11-17: *"Q145 a"*. **Decided: (a), no administrator rights:**
  - the elevated helper, its UAC path and its part of the installer are deleted;
  - the settings are written at user level;
  - Microsoft 365 Cloud Policy and Group Policy keys are only read, to show a value as "Set by your
    organization";
  - an existing account's offline period: the user is guided to Account Settings now, and OutlookAI
    writes the account's own profile value (`0x6649`) once the Exchange VM shows that Outlook
    honours it. That writer goes into OutlookAI.Core, under the Q154 rule;
  - Q142 dissolves with the prompt.
- **Q143 - which offline periods, 2026-10-11.** OutlookAI Settings took months 0, 1, 3, 6, 12, 24
  and days 0, 3, 7, 14 as two independent lists. *"unsure, do what you think is best to be complete
  and correct"*. **Decided:** exactly the eleven periods Microsoft documents, each written as one
  (months, days) pair: 3 days (0,3), 1 week (0,7), 2 weeks (0,14), 1, 3 and 6 months (1,0), (3,0),
  (6,0), 1, 2, 3 and 5 years (12,0), (24,0), (36,0), (60,0), and All (0,0). Nothing else is
  accepted, because Microsoft says an invalid value silently becomes 12 months (KB 3115009). 3 and 5
  years, which the old lists lacked, are confirmed on the Exchange VM.
- **Q151 - the policy values earlier versions wrote, 2026-11-17.** OutlookAI 3.0.0.319 to 3.1.0.325
  wrote the five as policies wherever the user's token could - the maintainer's workstation since
  2026-07-23 - and a policy locks Outlook's own setting. *"Q151 a - So I can see how it looks in our
  gui. Then after I will tell you to remove them."* **Decided: (a)**: they stay in place, labelled
  "Set by an earlier OutlookAI", and are removed on his word. Before they are, each account's own
  period is set to All: one account on his workstation reads 12 months under the policy's All, and
  removing the policy alone would make Outlook drop its offline mail older than that (inferred from
  Microsoft's KB 2733062). Since question 293 (b), 2026-12-31, they go by themselves when Outlook
  starts, in that order.

#### Pins, and how drafts are written - Q118, Q149, Q150

**Primer.** When a program asks for Outlook while it is closed, Outlook starts with no window - only
its icon by the clock, *"Another program is using Outlook..."* - and OutlookAI starts it that way on
purpose (the v3 plan's D33). In that mode Outlook ends when its last window closes, a draft's hidden
compose window included, so a session holds a never-shown Explorer, the pin, to keep it up (D49).
Q118 measured pins left behind (`McpServer/Docs/com-host.md`, "Pins left behind, measured"): a
session that did not start Outlook never closes its pin, and a pin left behind keeps a window-less
Outlook up that `Application.Quit()` does not end.

- **Q118 - pins left behind, 2026-10-11.** *"Q118 a - what about the special mode with the special
  icon in the systray?"* **Approved: (a)**, a pin lifecycle fix: a shared list of sessions; the last
  session out closes the pin; pins of dead sessions are closed; `outlook_health` lists the sessions;
  and a lock, so sessions that start Outlook at once make one pin. His question was researched the
  same day: the tray mode is Outlook's own "Another program is using Outlook" state, OutlookAI has no
  tray icon of its own, and pins exist only in that mode. **(a) is on hold** until Q149's
  measurement decides between pins only while drafting and no pins at all; `TODO.md` holds it.
- **Q149 - do drafts need a window, and pins; asked 2026-10-11, decided 2026-11-17.** On 2026-10-11:
  *"Q149 What happens if we drop the pin system? Why is it needed?"*, then *"I have serious doubts
  that the word editor needs a real window. Research this in more depth. I also have serious doubts
  that we need pins. Otherwise the special hidden outlook mode microsoft programmed would be
  hobbled. Research if this really is the case. Then ask the question again in a similar fashion
  updated with the research results."* What the research found:
  - the window-less mode is not hobbled: everything works there but the Word editor and what needs a
    compose window, such as Outlook's own signature insertion;
  - closing a compose window ends a window-less Outlook - Microsoft's rule that closing the last
    window ends Outlook - measured 7 of 8 on Office 2021, never on Office 2024;
  - the Word editor is refused only while the Outlook process has no window shown or activated
    (Office 2021); the draft's own window never has to be shown;
  - edits to a re-opened draft are kept only after activation (3 of 3 on Office 2021; on Office 2024
    400 of 400 bodies were lost without it).

  On 2026-11-17: *"Q149 d"*. **Decided: (d)**: measure first, on the test VMs, then choose between
  (b), keep Word, with pins only while drafting plus Q118's lifecycle work, and (c), write the
  draft's text as HTML through Outlook's object model, with no compose window and no pins. (c) is
  chosen only if its drafts are indistinguishable from today's.
  **Added 2026-12-28:** what the measurement said of the drafts' form ("no form-definition property", 100 of 100) was not
  shown: see the addition under Q208, and D3 in `Docs/research/q149-draft-text`. The comparison of HTML with today's drafts
  does not rest on it.
- **Q150 - after the user closes Outlook, 2026-11-17.** While an agent is still working, OutlookAI's
  next call that needs Outlook starts it again without a window (the v3 plan's D17), so the icon
  comes back within seconds. *"a"*. **Decided:** OutlookAI restarts it on the next call, as today.

#### Signatures - Q147, Q152 to Q160, Q162

**Primer.** Outlook keeps signatures as files - .htm, .rtf and .txt, plus a `<name>_files` folder
for pictures - in one folder per Windows user, and each mail account's defaults for new mail and for
replies and forwards in its Outlook profile. The MCP server lists them (`list_signatures`), creates,
updates and deletes them (`manage_signature`), the draft tools take a `signature`, and since the
compose-crash fix of 2026-10-04 OutlookAI inserts an account's default itself. All of it read the
default profile and one fixed folder; nothing read the profile Outlook runs on, administrator
policy, or roaming signatures, the ones Microsoft 365 keeps in the mailbox. Classic Outlook uses
those from version 2303, and only Microsoft 365 Apps is known to: never the maintainer's Office LTSC
2021, and Office LTSC 2024 is unmeasured. The add-in's task pane has one action, "Select the best
signature", over the add-in's own copy of the server's signature catalog. Research: q147-signatures.

- **Q147 - signatures, 2026-10-11.** *"Q147 a+b - OutlookAI should be able to handle
  creating/editing/deleting signatures and selecting signatures per message based on all signatures
  in the relevant account. This signature selection and management should be possible from both the
  in app gui as well as the mcp server."* **Decided: (a) and (b)**: (a) read the running Outlook
  profile and the Group Policy setting; (b) measure roaming signatures on the Exchange VM and handle
  them. Q158 narrowed the GUI half on 2026-11-17. Its research raised Q152 to Q161.
- **Q152 - how far roaming signatures are handled, 2026-11-17.** No supported interface reaches a
  mailbox's signatures, and Microsoft has no plans for one in Microsoft Graph. *"your
  recommendation"*. **Decided:** use Outlook's local copies, detect roaming, and refuse a local edit
  of a signature the mailbox manages. Whether OutlookAI also reads the mailbox's own signature
  folder is decided after a read-only measurement. It is never written. Measured since: Office LTSC
  2024 roams once the testbed's connected-experience policy values are removed (Q194's second R3 run,
  2026-11-18), and its roaming copy is named `<name> (<address>)`, which is what the detection looks
  for; on the maintainer's workstation, read without changing anything on 2026-11-18, none of its 4
  signatures is named like a roaming copy. The reading was settled by Q202 (a), 2026-11-18: never,
  because Outlook brings the signature down by itself.
- **Q153 - testing classic Outlook's roaming, 2026-11-17.** Only Microsoft 365 Apps is known to
  roam, and the testbed runs perpetual-licence Office by decision. *"your recommendation"*.
  **Decided:** no Microsoft 365 Apps in the testbed. Measure the mailbox side and what Office 2024
  does; classic Outlook's roaming is a known limit. What Office 2024 does was measured on 2026-11-18:
  it roams once the testbed's policy values allow it (Q194).
- **Q154 - one copy of the code, 2026-11-17.** The add-in and the server need the same signature
  logic, and the add-in kept its own copies of it, already drifting apart, because the "Phase-6
  no-coupling choice" kept it from referencing OutlookAI.Core. That choice is recorded only in the
  gitignored v3.MD (lines 64, 79-80, 144, 184 and 264) and cited in a comment of the add-in's
  signature catalog; Core builds for net48 too, so that the add-in could reference it. *"Q154 b -
  refactor everything to bring this pattern everywhere relevant. I want as much code shared as
  possible. And as a rule no code duplicated."* **Decided: (b)**: the add-in references Core's
  net48 build behind a small interface, superseding the no-coupling choice - and, as a standing rule
  now in `AGENTS.md` (Shared code), no code is duplicated. A survey of master 050e734 found 73 groups
  of duplicated code (`.work\dup-survey-2026-11\`: README.txt, inventory.tsv, members.tsv); its
  follow-up questions, Q163 to Q172, were answered on 2026-11-18 (the 2026-11-18 entry).
  `TODO.md` holds the refactor.
- **Q155 - which Outlook profile, 2026-11-17.** Outlook uses the profile it runs on, which is not
  the default one after `/profile` or the profile picker; OutlookAI read only the default profile,
  and with none recorded it merged every profile into one list. *"Q155 c - Always be explicit. A
  draft that needs a signature already is written in one of the accounts and send by that email
  which is a choice the agent made. It can match the correct signature. When adding the signature to
  a draft maybe suggest what signature matches with the used account."* **Decided: (c)**: every
  Outlook profile is listed, and every answer names its profile; changing a default needs an
  explicit profile and account; a draft's result says which signature went in, and suggests the one
  that matches the sending account.
- **Q156 - administrator policy, 2026-11-17.** Policy can forbid signatures or force one default on
  every account, and Cloud Policy overrides Group Policy. *"your recommendation"*. **Decided:**
  respect it: no signature where policy forbids them; a forced default is used, and a change of
  default is refused. A per-message choice under a forced default is allowed only if a measurement
  confirms that Outlook allows one.
- **Q157 - the draft tools' `signature`, 2026-11-17.** There was no way to ask for none,
  `update_draft` could not remove one, a result did not say which default went in, and a name was
  checked against every signature on the machine. *"Q157 a - make sure the agent understands from
  the mcp operation instructions"*. **Decided: (a)**: `signature` left out means the account's
  effective default; `"none"` means no signature, and in `update_draft` also removes the one there;
  only a name the sending account can use is accepted; the result says which signature went in and
  why. The tool descriptions and the server instructions spell this out.
- **Q158 - the add-in's part, 2026-11-17.** In full: *"I mean, in Outlook there is already an
  interface for signature management. So we do not have to implement that interface. Only for the
  mcp server. But inside of the outlook addon gui I do want the ai to auto select the correct
  signature. For example based on the language of the email so the difference between my kind
  regards en vriendelijke groeten signatures get set correctly. No need for an interface or
  dropdown. That is already part of outlook itself. Just a checkbox "Allow the AI to automatically
  choose the correct signature" (on by default) or something."* **Decided:** signatures are managed
  through the MCP server only; the add-in gets no editor, list or dropdown. In the add-in the AI
  chooses the signature itself - by the mail's language, for one - under one checkbox, "Allow the AI
  to automatically choose the correct signature", on by default. When it chooses is Q162.
- **Q159 - pictures and formats, 2026-11-17.** `manage_signature`'s update deleted a signature's
  `<name>_files` folder and rebuilt its .rtf from plain text, so editing a signature with a logo
  broke it. *"Have full support for existing signatures with pictures and new ones created by the
  user or the mcp server in all formats. The goal is that the mcp server can also tweak existing
  signatures without breaking or converting stuff."* **Decided:** full support, in every format, for
  existing signatures with pictures and for new ones the user or the MCP server makes; the MCP
  server edits an existing one without breaking or converting it.
- **Q160 - replies from a delegate or shared mailbox, 2026-11-17.** For mail in a store no account
  delivers to, OutlookAI inserts no default, and what Outlook itself does there is unmeasured.
  *"your recommendation"*. **Decided:** no signature for now, and the result says so; once the
  shared test mailbox exists (Q109), measure what Outlook does there and match it. Done on
  2026-12-29, without that mailbox: see Q203.
- **Q162 - when the add-in's AI chooses, 2026-11-17.** *"b"*. **Decided:** when it writes or
  rewrites the body, and when a reply or forward opens, matching the language of the mail being
  answered. It never replaces a signature someone chose by hand, and never changes a mail as it is
  sent. It waits for the add-in's reference to Core (Q154); `TODO.md` holds it. His answer to Q225 on
  2026-12-15 took back the choice when a reply or forward opens (the 2026-12-15 entry).

#### Tests and scans - Q144, Q146, 2026-10-11

- **Q144 - keeping a time zone that is not UTC.** Since Q126 (a) the non-live suite runs only in
  UTC, so a test that uses the machine's own zone as the "other" zone proves only the identity there;
  `TODO.md`'s item names the tests found and five directions. *"whatever you think is best"*.
  **Decided: (b) and (c)**, that item's directions (2) and (3): the build VM stays on UTC; a short
  second pass in W. Europe runs the tests marked as zone-sensitive, and a check fails a
  zone-sensitive test that is not marked; and tests are rewritten to set their own zone as they are
  next touched.
- **Q146 - the threat model of the release's CodeQL scan.** The release runs CodeQL's default threat
  model, under which only network input is untrusted, and the product reads none.
  `local,!environment` gave 6 results over 0ccf5df, one of them real - the elevated helper's path
  read from HKCU, which goes with Q145 (a). The MCP server's real input, an agent's tool arguments,
  is read by the MCP SDK outside the analysed source, so CodeQL never sees it (inferred). *"whatever
  you think is best"*. **Decided: (b), then (d)**, the `TODO.md` item's directions (2) then (4): the
  release's scan runs with the threat model `local,!environment`, every result fixed or recorded with
  its reason; then the MCP tools' parameters are modelled as untrusted input.

#### Working in parallel - 2026-11-17

*"try to parallalize as much as possible. Even create extra virtual machines if you think that can
speed things up."* Since then several agents work at once, each in its own worktree, and one adds
build VMs and clones of the Outlook guests. `AGENTS.md`'s rules for test VMs cover the new ones too.

### 2026-10-04, autonomous - the compose crash: dumps on the guests, the cause, and a compose that never hands Outlook that close

**Primer.** OUTLOOK.EXE crashed now and then in the live compose tests on both Outlook guests (runbook
4.1e, 4.2f, 4.5), and the guests kept no dump. They do now, and the 30 dumps of this work all read the
same: an access violation at `OLMAPI32.DLL+0x2E411`, on Outlook's main thread, inside the client's
`Inspector.Close` on the hidden compose inspector of an item `Items.Add` had just returned (runbook 4.6).
Five decisions were taken on the maintainer's behalf.

**1. How the guests keep dumps.** *Options:* (a) the runner arms Windows Error Reporting's LocalDumps key
after every restore, with its own checkout's script; (b) new frozen checkpoints with the key in them;
(c) a scheduled task in the guest; (d) dumps only when asked for. **Decided: (a)**
(`Testbed/guest/Set-OutlookCrashDumps.ps1`, `Invoke-LiveTierOnGuest.ps1`). No checkpoint changes, so the
frozen instants of 4.5 and their T1 pins stand; any commit is dumped, an older one too. (b) means two new
frozen instants, new pins and minutes off the 90-minute window; (c) never runs, because a restore resumes
a running guest with no logon; (d) loses the next crash the way the last ones were lost. **Undo:** revert.

**2. How the dumps are read.** *Options:* (a) a minidump reader written here, unwinding with Windows' own
`dbghelp.dll` (`StackWalk64`) and naming frames by export, no symbols; (b) the Debugging Tools for Windows,
which need a Dependencies exception; (c) Microsoft's public symbols. **Decided: (a)**
(`Testbed/host/Read-CrashDump.ps1`). Nothing outside Windows, and enough here: the faulting function's own
bytes, the broken holder it was resetting, and the `Invoke` frame's arguments named the call. (c) was
checked and has nothing to give: Office publishes no PDB for this build (404 for `outlook.pdb` and
`olmapi32.pdb`), only Windows' own modules answer. No exception was asked for. **Undo:** none needed.

**3. The fix.** A scratch soak - `new_draft` 400 times in a row - crashed about once in 40 (4 crashes in
171 new drafts), and twelve variations of the compose changed nothing that mattered (runbook 4.6, item 5).
*Options:* (a) never open an inspector on the object a creator returned: save it, re-open it by EntryID and
compose there the way update_draft revises a draft; (b) a pause before the close (2 s: one crash in 237);
(c) keep Outlook's own signature injection and end that inspector with `MailItem.Close` (one in 309); (d)
compose by HTML alone, without Word, which drops the placement contracts of D46 and A1; (e) leave it, as
Outlook's fault. **Decided: (a)** (`ComposeReopened`, `T1/ComposeOnReopenedDraftTests`): no crash in 2,400
new drafts, nor in 20 compose-class and 4 full-tier runs. (b) and (c) only make it rarer; (d) gives up what the Word path exists for; (e) leaves
users' Outlook crashing about once in 40 drafts. *Its cost:* new drafts now take update_draft's off-screen editor
promotion (`Activate`) on a windowed Outlook too, as revisions always have; nothing reaches the screen.
**Undo:** revert `0301332` and `ccab5c9`.

**4. The account's default signature.** Outlook adds it only in the inspector the fix may not open, so
drafts for an account with one came out without it. *Options:* (a) OutlookAI inserts the configured
default itself - the profile's "New Signature" or "Reply-Forward Signature", in Outlook's default profile,
the view `list_signatures` and `manage_signature` use - only when the agent named none and Outlook injected
nothing; (b) no default signature in agent drafts; (c) item 3 (c) for accounts that have one; (d) read the
running session's profile instead of the default one. **Decided: (a)**, through the path a named signature
already takes. (b) loses what users get today, (c) is the crash, and (d) would make the draft disagree with
`list_signatures`. **Not covered, and not measured:** a signature Outlook picks by other means - roaming
signatures kept in an Exchange Online mailbox, a Group Policy MailSettings value - and an Outlook running on
a profile that is not the default. **Undo:** revert `ccab5c9`.

**5. The soak test stays scratch.** *Options:* (a) build it as scratch commits outside the branch, with
git plumbing, and describe it in the runbook; (b) commit it as an opt-in live class. **Decided: (a)** - a
400-draft loop is a measuring instrument, not a contract, and the compose classes plus the T1 pin carry the
contract. Runbook 4.6 describes it well enough to rebuild. **Undo:** none needed.

### 2026-10-04, autonomous - Q125 carried out: the SDK's security analysers, CodeQL locally, a package gate

**Primer.** Removing the GitHub CI also removed CodeQL's scan and the pull-request dependency review.
The maintainer chose (b) - turn on the security analysers the .NET SDK ships, in the builds of both
code bases - plus an exception to the Dependencies rule letting CodeQL run locally, and leaned
towards `dotnet list package --vulnerable` as a release gate. AGENTS.md (Build and Release,
Dependencies) now holds the rules; this entry holds the choices made on his behalf.

**What the analysers found, and what became of it.** MCP server, 78 sites: CA5392 (71 P/Invokes
with no DLL search path) FIXED - every assembly now loads its DLLs from System32 only; CA2100 (the
index client's OLE DB command) suppressed - every statement comes from `WsSqlBuilder`'s allow-list
and quote-doubling, the provider takes no parameters, and WS-SQL is read-only; CA5351 (MD5 in a
test, reproducing Outlook's ConversationId) and CA5394 (a fixed-seed `Random` in a test) suppressed.
Add-in: the same System32 fix covers its 16 P/Invokes and the elevated helper's 12 - for the helper,
which runs as administrator from the per-user install folder, a planted `wtsapi32.dll` (not a
KnownDLL) would have run elevated: the one real security fix here. CA5386 (the updater's
`|= Tls12`) suppressed, measured: in the legacy TLS state the add-in runs in, the analyser's own fix
(`SystemDefault`) fails against GitHub outright, and `|= Tls12` is the only setting that reached it.

**Decided on his behalf, each with what it beat:**
1. *The level: Security only, `10.0-all`, every finding an error.* Beat "recommended" (misses the
   injection, deserialisation and DLL-search rules), every category at "all" (thousands of style
   findings), `latest` (an SDK update would change the rules under a passing build) and warnings
   (unread in a scripted build).
2. *Every project, tests included* - the tests run against real mailboxes. Beat shipped-only.
3. *The add-in imports the SDK's own analyser targets* through an SDK-resolved import
   (`NetSecurityAnalyzers.targets`). Beat a NuGet package (its build has no restore), a hard-coded
   SDK path (breaks on every SDK update) and a second, SDK-style project over the same sources.
4. *CodeQL on the workstation, build-mode none, the `security-extended` suite, CodeQL's default
   threat model.* Beat the build VM (offline: 700 MB of staged media and VM time per run), a traced
   build of the add-in (full VSTO type resolution, but a build through the Q81 path for every
   scan) and the narrower default suite the old workflow ran. Whether the release should also count
   local input as untrusted is left open (TODO.md): measured, it is 0, 6 or 174 more results to
   triage depending on how much of "local" is on. *Decided 2026-10-11 as Q146 and carried out
   2026-11-17:* local input except environment variables, then every MCP tool's parameters as
   untrusted input through the model in `Tools/CodeQL` (`Tools/Invoke-CodeQL.ps1` says how).
5. *The gate: every CodeQL result fixed, or triaged in `Tools/codeql-accepted.json` by rule, file and
   line hash with a reason; an entry that matches nothing is reported, not fatal.* Beat a
   severity threshold (a medium finding would pass untriaged) and inline suppression comments
   (scattered through the code, where the one reviewed list keeps every triage in sight).
6. *Release step 7, before the build: packages, then CodeQL; anything but exit 0 refuses - and "could
   not ask nuget.org" refuses too.* Beat a report-only step and a place after signing.

**First runs (2026-10-04):** CodeQL 2.27.1 over 04327b7 and 0ccf5df - 432 of 432 C# files, 55
security queries, no result; a probe commit with a DES/ECB cipher failed the gate and passed once
triaged.
The package check: six projects clean; Newtonsoft.Json 12.0.1 in a scratch project failed it.
**Not measured:** a release dry run with step 7 in it. **Undo:** revert the commit.

### 2026-10-03, autonomous - the indexed guest's first live runs: sixteen failures were the tests, one the product

**Primer.** The first full live run on `OutlookAI-Indexed` (e0802ca, runbook 4.2f) failed 17 of 123
tests. Thirteen stopped at "Store 'Corpus A' not found among 3 discovered index scopes", and four
failed on their own. Sixteen were tests that had never met an indexed guest with a 160,000-item
store, or an Office 2024 behaviour; the seventeenth found a product defect (item 5). Each is decided
here, with three failures another agent saw on the same guest (item 6), the crash in run 4 (item 7) and where
the guest rests (item 8).

**1. A store the discovery sample cannot reach.** The live tier found a store's index scope in a
2000-row unordered sample of mail rows, then, for an address-named store the sample missed, by the
mail addressed to it. The sample held 1,941 rows of another profile's 20,000-item store, 59 of the
hub's, 1 of the bystander's and none of Corpus A's, and no address names Corpus A. *Options:* (a) add
the index's own store-root listing as a third step - the listing the product's store map already
reads - taking the one root of that name with anything indexed below it; (b) resolve the scope
through the product's store map (Microsoft's store hash) in the fixture; (c) a bigger or ordered
sample; (d) take Corpus A out of the indexed stores. **Decided: (a)** (`T2/LiveIndexScopes`,
`T1/LiveIndexScopesTests`): it finds every store the index holds, names its failure, never guesses
between two roots of one name, and refuses a root with nothing below it; (b) needs the COM store
details and the hash inputs in a fixture that measures the index on its own, (c) only moves the
cliff, and (d) would stop measuring the one store the latency bounds exist for. **Undo:** revert.

**2. The fresh-mode frontier at the index's precision.** `LiveFreshModeTests` accepts an index hit
only when the index frontier covers the send. The index served the hit with its frontier at
16:02:34.0000000Z for a send at 16:02:34.3804579Z: it had indexed the arrival within the second, and
keeps whole seconds. *Options:* (a) compare at whole seconds; (b) compare with the arrived item's own
indexed time; (c) a fixed tolerance; (d) demand the live sweep win. **Decided: (a)** - it is the
precision of the data; a frontier a whole second behind still fails. (b) needs a second query for the
same answer, (c) is arbitrary, (d) would race a fast indexer. **Undo:** revert.

**3. The pin release must not reconnect.** On Office LTSC 2024 closing the last visible window
raises Quit (the D49 entry below), so in `LiveDisconnectRecoveryTests` the parked windows' close
ended the pre-existing Outlook, and the step that releases its pin reconnected - into an Outlook
shutting down (RPC_S_SERVER_UNAVAILABLE); against one already gone it would have STARTED Outlook.
*Options:* (a) release the pin only on a session that still answers, and read the two RPC
disconnect codes in that race as "already quitting"; (b) a gateway call that never connects; (c)
catch every exception. **Decided: (a)**: the wait that follows still proves Outlook exited; (b) is
product surface for one test, (c) would hide a real failure. **Undo:** revert.

**4. The apostrophe test asserted the zero-row guard's old contract.** It demanded "matched NOTHING
in the index" stay quiet whenever the merged answer was non-empty. Gap G5 changed the product on
purpose to judge the INDEX tier's own rows (`T1/SearchCoverageClaimTests`), and no indexed hub had run
the test since; on this guest the folder, created a second earlier, was new to the index and the
guard said so. *Options:* (a) hold the test to G5 - flag and sentence agree, an index row for the
item keeps the guard quiet, an unindexed hub never trips it; (b) revert G5; (c) wait for the index to
reach the folder, then demand silence; (d) drop the assertion. **Decided: (a)**; (b) would undo a
decision for a stale test, (c) is the stronger proof of the escaping and is left as a possible
follow-up, (d) would be loosening. **Undo:** revert.

**5. A folder's own index row came back as a search hit - a product fix.** `search` on the hub
with no query returned 100 hits for a store of 68 items. Counted by store, tier, folder and item
class (two runs): 67 mail items, 12 contact cards and 21 rows of `System.Kind = folder` - one for
every folder of the store, its root, Calendar, Quick Step Settings and the emptied subfolders in
Deleted Items included - undated, with no item segment in their URL, and nothing a caller can open.
Gap B3 dropped the kind predicate under a mapi scope on purpose, so an appointment or a contact card
is admitted as over-return a caller can see; a folder was never meant to be a hit (the overnight
review recorded folder rows as rows "no search returns"). *Options:* (a) drop a row that is of kind
`folder` AND addresses no item (no EntryID decoded from its URL) in the index tier's admission;
(b) drop every message-level row whose URL addresses no item, on the URL alone; (c) put a kind
predicate back under a scope; (d) leave it, and count only items in the test. **Decided: (a)**
(`IndexRowFilter.IsFolderRow`, T1 `IndexRowFilterTests`): both halves are required, so an item is
never taken for a folder on its kind and a zipped-folder attachment stays an attachment; (b) would
also drop the synthetic rows a large part of T1 builds its searches from and rests on a decode the
product never needed for admission, (c) would undo B3, (d) would hide a defect users see. **Undo:**
revert the commit.

**6. Three failures another agent saw on this guest, not reproduced under the procedure.** A
folder-path run from `CP-17C` (coordinator heads-up) failed `LiveMoveArchiveTests.MoveChain`
("hub archive resolution failed after archiving: NoDesignatedArchiveFolder", which left an item in
the hub's Archive and failed five later tests' hub check), `LiveSweepScopeTests.ControlledCorpus`
(its self-sent mail never arrived through the mail sink) and the apostrophe test (item 4). That run
staged the suite onto the checkpoint's running Outlook: no graceful restart, no step 9a or 9a-ii.
Here MoveChain passed in all five full runs and in a narrowed run that restarted the guest but
skipped 9a; ControlledCorpus passed in all five. *Options:* (a) no code change - the one
condition every pass shares and the failing run lacked is the graceful restart, which
`Invoke-LiveTierOnGuest.ps1` makes unconditional - and keep the question open until it recurs under
the procedure; (b) re-read the Archive designation from a fresh store object in the test's verify
session, unproven against a failure nobody can reproduce; (c) reproduce it with a run that skips the
restart. **Decided: (a)**, with the question kept in `TODO.md`; (c) is the way to close it. *(Closed 2026-12-28
without it: the failing run lacked `3f50c16`.)*

**7. Outlook crashed inside Word once, after master's all-kinds data was merged.** Run 4 (the merged
master on `CP-18C-ALL-KINDS`) lost `OUTLOOK.EXE` in `LiveDraftOptionsTests.NewDraft_Hub_SignatureOverride_*`:
`wwlib.dll`, `0xc0000005`, and the class's next two tests failed while it went. Run 5, the same commit
and checkpoint, passed 122 of 122 with no crash. The signature path that test drives captures and
releases every Word object it touches, unlike the guest-two crash, which stopped once every COM child
object was released; and the guests keep no crash dumps, so there is nothing to read. *Options:* (a)
take the green run, and make the next crash leave a dump - Windows Error Reporting's LocalDumps for
`OUTLOOK.EXE` on both guests - before chasing it; (b) rerun the draft-options class in a loop until it
reproduces; (c) review Word's threading in the signature path now, without evidence of where it
faulted; (d) call it Office's. **Decided: (a)** (`TODO.md`); (b) costs guest hours for a 1-in-5 event
with nothing to read when it hits, (c) has no fault site to start from, (d) is unearned.

**8. Where guest one rests.** The green run's checkpoint is `CP-19C-LIVE-GREEN` (child of
`CP-18C-ALL-KINDS`). *Options:* rest on it, or on `CP-18C-ALL-KINDS` with the 30/60 settings.
**Decided: `CP-18C-ALL-KINDS`** - the base the coordinator named and every agent's phase restores; the
green state is a run's end, with a hub the next run rebuilds anyway, and stays beside it as evidence.

### 2026-10-03, autonomous - D49 on Office LTSC 2024: the show-me window was the lifetime pin itself

**Primer.** D49: a live session holds a non-displayed Explorer - the lifetime pin - so that an
Outlook OutlookAI started without a window does not exit when the last window closes. On the test
guest (Office LTSC 2024, 16.0.17932) `LiveDisconnectRecoveryTests` failed in every run (runbook 4.1e,
F9): Outlook started headless, `goto_folder` put one window on screen, the window was closed, and
Outlook exited, with the session still reporting itself pinned. The question set: which kinds of
window Office 2024 counts as keeping Outlook open - then fix, or scope the test to what is measured.

**Measured** (two probes on the guest, Explorer windows only, nothing in any mailbox touched; the
maintainer's own Office was not touched). Probe v2: whatever was kept open first - nothing, a hidden
Explorer, a displayed Explorer parked off-screen and hidden - closing the shown window ended Outlook;
but `Explorers.Count` stayed 1 after a second Explorer was added, and with a first Explorer on
screen no second window appeared at all - a confound. Probe v3 resolved it: `Explorers.Add` on the
folder a non-displayed Explorer already shows returns THAT Explorer (the same COM object, the count
unchanged); on another folder it makes a new one; and closing the new window leaves Outlook running,
held by the non-displayed Explorer, even after the client released every reference. So the pin
works on Office 2024 - and the show-me path was displaying the pin itself, because the pin sits on
the default Inbox and `goto_folder` on that Inbox was handed the pin by `Explorers.Add`.

**Options.** *(a)* Never let the show-me path return an Explorer that already existed: when `Add`
hands one back, open the window on the store's top folder and navigate it to the folder asked for.
*(b)* Pin on a folder no show-me call asks for. *(c)* Accept that Outlook ends with the window on
Office 2024, scope the test to that and rely on the re-attach. *(d)* Re-pin after every show-me call.

**Decided: (a)** - a fix, because the measurement shows Office 2024 can keep the promise. It changes
nothing where `Add` makes a new Explorer, as the maintainer's older Office presumably does (T1 pins
both shapes), and it does not depend on which folder a caller asks for, as *(b)* would; *(c)* would
drop a promise the build can keep, and *(d)* would still have shown the pin. An Explorer counts as
existing when it is a registered pin OR the count did not go up, because a pin another session made
is reached through another apartment's proxy, which the registry does not hold. `LiveDisconnectRecoveryTests`
is unchanged. **Not measured:** the maintainer's Office build, and whether `ActiveExplorer()` can
return another session's hidden pin (`TODO.md`). **Undo:** revert the commit.

**Then measured, and decided a second time (same day).** With the fix in, the test still failed in
every full-suite run - two Explorers present, the pin's reference held - and passed when run alone.
Five more probes never reproduced the exit; a ninety-second subset run (the show-me tests plus this
one) did, and two scratch builds bisected it: without the session's Application Quit sink the test
passed, with it it failed. **Office LTSC 2024 raises `Quit` when the user closes the last VISIBLE
window, even though the hidden Explorer then keeps Outlook running.** The session hears it (SF-2),
the gateway drops it, and its `Dispose` - because that session STARTED this Outlook - closes the pin
("leave Outlook as you found it"), so Outlook ends. Alone, the test's pin belonged to another session,
which kept it; in the suite the session that re-started Outlook pinned and promoted itself.
*Options:* (i) keep honouring Quit - the user closing Outlook's last window is quitting it on Office
2024, and closing the pin on Quit is also the only thing that lets the user's own Exit end an Outlook
OutlookAI started (a pin left in place keeps it running, measured for the D49 dispose rule); (ii)
treat Quit as a hint and keep the pin until the process really exits - then the user's Exit would
leave Outlook running headless for as long as the server lives; (iii) drop the Quit sink - the same
cost as (ii) on Exit, plus SF-2's early release. **Decided: (i)**, and the test is scoped to it, not
loosened: when Outlook ends on the close, it passes only if the promoting session started Outlook,
the window was not the pin (two Explorers before the close), and the session was ended by the QUIT
EVENT - a process exit first would be a crash; the reattach that follows must still bring Outlook back
headless. Otherwise Outlook must survive, as before. Made observable by `OutlookComSession.GoneSignal`
and `ComGateway.LastSessionGoneSignal` (diagnostics, like `QuitSinkActive`). **What a user sees:**
closing the window OutlookAI showed ends an Outlook that OutlookAI itself started, as closing Outlook
would; OutlookAI starts it again, without a window, on its next request. **Undo:** revert the scoping
commit; the test then holds every build to "survives" and fails on Office 2024 when OutlookAI started
Outlook.

### 2026-10-03, autonomous - a subject override's conversation id outside Exchange: the promise is scoped, not dropped

**Primer.** `reply_draft`, `replyall_draft` and `forward_draft` take a `subject` override. Assigning
a subject makes Outlook regenerate the draft's conversation index, so since A3 the product restores
the child index and the source's topic after the rename (`conversationTopicPreserved`), and
`T2/LiveDraftOptionsTests` also held the renamed reply to its SOURCE's ConversationId. On the first
guest runs - a POP3 data file under Office LTSC 2024 - that one assertion failed every time (runbook
4.1e, F8), and three attempts to make the product keep the id were taken out again: restoring the
index-tracking flag, writing `PR_CONVERSATION_ID` back (refused: "does not support this operation")
and setting the subject as `PR_SUBJECT`.

**The measurement** (bisect run E4b, 2026-10-03, through `T2/ConversationIdHashes`): the renamed
reply's id is MD5 over the upper-cased KEPT topic in UTF-16LE - and not a hash of the new subject in
any of the four encodings tried; the seed's and the plain reply's ids are their index header's GUID
(bytes 6-21). So outside Exchange it is the topic the product restores that decides the id: the
override does not start a conversation of its own, and it does not keep the original's either.

**Options.** *(a)* Scope the same-id promise to Exchange and hold every other store to the measured
derivation. *(b)* Drop the id promise everywhere. *(c)* Keep it everywhere and leave the test red on
every data-file store. *(d)* Refuse the override outside Exchange.

**Decided: (a)**, by the coordinator on the maintainer's behalf. The id is the hash of the topic the
product keeps, not of the new subject, so outside Exchange the promise is not void - it is a
different, exact one, and *(b)* would throw away an assertion that pins it. **What changes for a
user** of a POP3/IMAP mailbox or a data file: a renamed derived draft keeps its index thread
(recipients' clients thread it as before) and its topic, but its `conversationId` is not its
source's, so a lookup by the source's id does not find it. The subject hint of the three tools says
so; Exchange is unchanged - its half was proven on the maintainer's workstation and no test guest can
re-measure it, so a store whose type cannot be read is held to that stricter promise.

**What was done** (on the maintainer's behalf, for review): `DerivedSubjectHint`, the result models'
comments and `McpServer/README.md` state it; `LiveDraftOptionsTests` asserts per store kind - the
source's id on Exchange, the kept topic's hash elsewhere - for the renamed reply and, newly, the
renamed forward. **Not measured:** `update_draft` renaming a reply draft takes the same restore path,
but no live test renames a derived draft through it. **Undo:** revert the commit; the test goes back to
one promise for every store and is red again on the guests.

### 2026-10-03, autonomous - Q11 ANSWERED by measurement: a table reports a date in the zone its column spelling asks for

**The measurement.** The first live runs on a test guest (`OutlookAI-Unindexed`, Office LTSC 2024
16.0.17932, W. Europe at UTC+2) ran `T2/LiveTableSortProbeTests` (removed since), which reads the same rows through a
table and through the opened items. Under the EXPLICIT built-in name `ReceivedTime` the raw table
value equalled the opened item's own LOCAL `ReceivedTime` (13:44:18 for an item received 11:44:18Z),
on both stores read; under the NAMESPACE reference `urn:schemas:httpmail:datereceived` the same
folder's rows read in UTC. So neither "UTC" nor "local" was right for every column.

**What it cost.** The exhaustive scan adds the explicit name first, and `ComDateValue.FromTableValue`
took every table value as UTC, so its resume cursor sat one offset LATE at UTC+2: run 1's
`LiveResumableScanTests.APagedScan` got ordinal 24 again on a page after one that had ended at
ordinal 7. West of UTC the same misreading moves the cursor EARLY, which skips mail and reports the
scan complete - the failure the question was raised about.

**What was done** (commit `7016f76`, on the maintainer's behalf, for review):
`ComDateValue.FromTableValue(value, columnProperty)` decides by the spelling - a namespace reference
(`urn:`, `http://`, `https://`) reads as UTC, an explicit name converts as an item value - and the
scan, the sort probe and the date-kind probe pass the spelling they added. The census
(`CensusTableRow.ReadUtc`) still reads every value as UTC: it compares its own readings with each
other, so a fingerprint taken through the explicit column is offset but consistent, and only the
instant it would print is wrong (`TODO.md`). Undo: revert `7016f76`; the old one-argument reading is
still there for namespace columns. *(2026-12-21: the census passes the spelling too, and the
`TODO.md` item is gone - `CHANGELOG.md`, Fixed.)*


Answers move here with the date and the reasoning, so a future reader sees not just what was chosen
but why, and what the alternative was.

### 2026-08-18 - Q3 ANSWERED: no warn tier at all, fail only on what actually truncates

The question was whether `search` should sit at 87% of the cap. The maintainer rejected the framing,
and rightly: **"I want to fail the build the instant a change means something becomes too big. I want
to allow everything that fits without getting truncated. I want no warnings for something
approaching a limit."**

That kills the 75% warn tier outright. The argument for it was early notice on a silent cliff - the
server cannot detect its own truncation, so noticing before crossing is the only defence, and
`search` had once reached 3912 characters precisely because nothing flagged the growth. The argument
against is stronger: a warning that fires on three strings every single run, none of which will ever
change, is wallpaper. It trains everyone to ignore the channel, which makes it worse than nothing on
the day it matters.

Consequences, both following from "allow everything that fits":

- **The 75% warn tier is removed.** No approaching-a-limit output at all.
- **The house cap on parameter descriptions goes too.** Measurement established the client does not
  truncate them at any length - 20,000 characters arrive intact - so they always fit, and a rule that
  rejects text the client delivers whole is exactly what the maintainer ruled out. Sizes are still
  REPORTED, because that is the number a future per-tool bucket would be judged against, and the
  re-measure trigger stays documented.
- **What still fails the build:** a tool description or the server instructions exceeding 2048 UTF-16
  code units, which is the boundary the client was measured to cut at.

`search` at 1791 is therefore simply fine, and stops being flagged forever.

### 2026-08-18 - Q4 ANSWERED and shipped: per-store sweep windows for unscoped searches

Asked whether an unscoped search should pay roughly five extra index queries so every account gets a
window sized to its own index frontier, rather than one window from the profile-wide frontier.
Answered "proceed, completeness outranks cost", and shipped in `0503d39`.

Measured after the fact: **33-39 ms added per unscoped search** on a two-store catalog, against store
frontiers that sat **11 minutes 19 seconds apart** - so the single window really was eleven minutes
short for one store, on every search, silently. The larger half of the fix was not the map but the
fallback: a store missing from the index catalog used to inherit the profile frontier, the narrowest
window on the machine handed to the one store whose gap nobody had measured. It now gets the widest.

### 2026-08-18 - Q2 and Q6 ANSWERED by measurement, not by reasoning

**The questions.** Q2 asked whether Claude Code's documented "truncates tool descriptions and server
instructions at 2KB each" could be trusted at all, and in which unit - characters or UTF-8 bytes -
since the guardrail hedged by measuring both and failing on the larger. Q6 asked two things the same
sentence leaves open: whether `inputSchema.properties[*].description` is capped at all, and whether
the 2 KB is per STRING or per serialized tool. Q6's second half was the one that mattered, because
under the per-tool reading the 2026-08-17 trim - moving `search` detail out of the description and
onto its arguments - would have moved text from one capped bucket into the same capped bucket, and a
fix reported as solving the problem would have solved nothing.

**The evidence.** An interception experiment against Claude Code `2.1.234` on Windows 11, run
2026-08-18: a local HTTP endpoint stood in for the API (`ANTHROPIC_BASE_URL` plus a throwaway
`ANTHROPIC_AUTH_TOKEN`), captured the client's outbound `POST /v1/messages`, and the `tools` array
the model actually receives was read byte for byte. Reproduced against two models, byte-identical,
because the cut is client-side. Not a model's recollection of what it received - the wire.

**The answers.**

1. **Per string. There is no per-tool bucket at all.** A probe entry of 17,411 bytes and another of
   20,172 bytes both arrived intact, as did 202 tools totalling 348,314 bytes of serialized entries
   in one request. **So Q6's dangerous reading is disproved and the `search` trim was valid** - it
   moved text out of a capped string into an uncapped one. (348 KB establishes no cap at 348 KB, not
   that none exists above it.)
2. **UTF-16 code units, never bytes.** A 2,048-character description weighing 6,004 UTF-8 bytes
   arrived whole, and two strings of very different byte lengths were cut at the same CHARACTER
   offset. Units rather than code points, and the cut is surrogate-aware (2,047 rather than splitting
   a pair).
3. **Parameter descriptions are not capped at any length.** 20,000 characters through intact. The
   documentation's silence about `inputSchema` is accurate, not an omission.
4. **Boundary:** cut when `length > 2048`, so exactly 2,048 passes and 2,049 does not - measured as a
   triple in one run. A cut string reaches the model as its exact prefix plus a 13-unit marker
   (U+2026 HORIZONTAL ELLIPSIS, space, `[truncated]`), so 2,061 units in total.
5. **The marker is invisible to us.** It is appended after our JSON-RPC response has left, with no
   error, notification or re-request: **a server cannot detect its own truncation**, and no test in
   this repo ever will. A model can, so "did that arrive whole?" is answerable by asking and
   unanswerable by logging.

**What changed as a result.** `DescriptionBudgetCiTests` now measures UTF-16 code units alone
(`string.Length`) instead of `max(chars, UTF-8 bytes)`. Failing on bytes could only ever produce
FALSE failures - it rejected text the client delivers whole - and on today's surface it changed
nothing at all: all 132 wire strings are pure ASCII, so no measured size moved and the warn tier is
unchanged (`search` 1791, `update_draft` 1593). The guard is now right rather than accidentally
harmless. The 2048 applied to parameter descriptions was **kept but relabelled** as
`HouseParameterBudget`, a separate constant with its own reasoning: it floats with a client version
we do not control and get no signal about, and `BodyHtmlHint` is one constant reused across five
drafting tools, so one over-long shared parameter description would be five silent truncations the
day a release starts cutting schemas. **That last part is superseded by Q3 above** - the maintainer
ruled that a limit which rejects text the client delivers whole is a false failure whatever the
future risk, so `HouseParameterBudget` is gone and parameter sizes are reported without a budget;
the re-measure trigger it was guarding is documented rather than enforced. The rest of this record
stands. The marker is recorded as `ClientTruncationMarker` - not as a
detector, which is impossible, but because it is the string a human greps for in a transcript when
something looks cut - and the guard now also fails if a shipped description ever CONTAINS it, which
would mean already-truncated text was copied back into source.

**The caveat that replaces the old uncertainty.** This is one client at one version, and nothing
watches it: no version header, no notification, no server-side signal when it changes. The number is
only as current as its date. Re-measure at client-bump time; the change worth re-measuring for is a
release that introduces a per-tool bucket, which would cut large schemas on day one and silently.

### 2026-08-18, autonomous - a measured defect jumped the queue

The overnight sweep measurements found that DASL date literals are emitted as `MM/dd/yyyy` while
Outlook parses them in the machine locale, which here is day-first. On any date whose day is 12 or
lower - about 40% of days - the day and month swap silently. Measured consequences: an `exhaustive`
search for 1-5 August returned 48 items from April and May; a sweep window starting 5 September was
read as 9 May, blew the 30 s budget and killed the COM host; and a 7-day empty-index window opened
today would be read as a future date, so the sweep selects nothing while reporting `foldersSwept: 4`
and `freshness: "live"`.

I moved this ahead of the four fixes you approved, without asking, because it produces silently wrong
search results and the alternative was leaving it in place for hours. If you would have sequenced it
differently, that is the call to correct.

### 2026-08-18, autonomous - three sweep constants kept, with evidence

`SweepSafetyMargin` (10 min), `EmptyIndexSweepWindow` (7 days) and `SweepPerFolderCap` (200) were all
marked "Open - needs measurement". All three are now **Kept - defensible**, measured over 43 sweep
samples and 177 index-frontier probes on the real profile; the numbers and their spread are in
`Docs/magic-numbers.md`. Two honest gaps are recorded there rather than papered over: the 7-day
window's cost is a prediction from a measured cost model rather than an observed sweep, because the
window cannot be widened through the shipped tools; and indexing latency could only be sampled during
one overnight hour, so its spread is a floor rather than the whole picture.
