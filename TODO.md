# TODO

- [x] **CLOSED 2026-09-15 - do NOT build the Office licence preflight. Both reasons it ever had
  were measured false.** Kept in full rather than deleted, because the reasoning is the useful
  part and because a future measurement could reopen it.

  **Reason 1, measured false in the morning.** The item was written on "past grace, Office drops
  into reduced functionality". That term does not appear in Microsoft's volume-activation
  documentation for Office LTSC 2024 at all - it is an Office 2007 era term and, separately, a
  Microsoft 365 *subscription* term whose view-and-print app list has never included Outlook. The
  documented terminal state for a volume KMS client is **"Unlicensed notification"**: nags and a
  red title bar, no functional loss described. Measured on the guest at `LicenseStatus=5`,
  `GracePeriodRemaining=0`: Outlook still runs and **every COM read this project uses still
  works**.

  **Reason 2, measured false the same afternoon.** The rewritten reason was "the startup-hang
  risk is unquantified" - nobody had established whether a modal activation prompt appears at
  Outlook **cold start**, which would leave `CreateObject` "stop responding and never finish".
  The guest was restarted so `OUTLOOK.EXE` was genuinely not running, the probe asserted that
  before touching COM, and then:

      CreateObject returned in 3.7 s; full bind in 4.4 s - v16.0.0.17932, 1 store(s), 0 account(s)

  No dialog: titled windows in session 1 were enumerated before and after, none either time.

  **What was left was "241 ms is cheap", which would justify adding a check to anything.** On the
  standing rule - *if it does not impact our work, do nothing* - that is not enough.

  **The argument that once carried it, and why it expired.** It read: *a cadence that depends on
  remembering gets skipped exactly once, and then the tier stops with no visible cause.* A
  three-week absence duly skipped it and the guest was found 7 days past grace. But **the tier
  did not stop - nothing stopped.** The clock worth watching was the corpus, which went 27 days
  stale with its 1-day and 7-day windows emptied, and `corpus-verify` was already watching that
  one fail-closed.

  **Consequence, decided the same day: the monthly rebuild cadence is RETIRED** - see
  `Testbed/MEDIA.md`. It existed because this clock was believed to disable the guest. Two
  triggers replace it, neither a calendar: `corpus-verify` refusing, and a rebuild before a
  release so the from-nothing playbook is exercised at the moment it matters.

  **What would REOPEN this.** Two things are unmeasured, and neither is evidence of impact - they
  are gaps in evidence: the **write** path (`CreateItem`/`Save`/`Move`/`Delete`/`Send`), which
  mailbox-safety rule 1 puts out of a probe's reach, and whether notification mode escalates
  further over time. If either turns out to break something, **the detection recipe is already
  written down in `Testbed/MEDIA.md`** and the gate can be built from it: `SoftwareLicensingProduct`
  filtered server-side on Office's `ApplicationID` **and** `PartialProductKey IS NOT NULL`. All
  three parts are load-bearing - it works unelevated; the server-side filter is 241 ms against
  10,679 ms for enumerate-then-filter; and without the `PartialProductKey` clause a healthy
  machine returns keyless catalogue rows at `LicenseStatus=0`, so "any row not Licensed" fires
  everywhere forever. Branch on `LicenseStatus` **before** reading `GracePeriodRemaining` - on a
  licensed KMS client that field is the 180-day renewal countdown, not an expiry. And do not let
  "query failed" and "no Office found" collapse into one answer: `sppsvc` starting can return zero
  rows transiently, and collapsing them fails the check **open** on precisely the fault it would
  exist to catch.

  The *live* number stays out of the repo - it is a fact about one machine. Dated measurements in
  `Testbed/MEDIA.md` are history, not a threshold, and are fine.

- [ ] **ENFORCE, IN CODE, THAT THE WORKSTATION IS READ-ONLY FOR LIVE TESTS (Q72 decided; Q74 is how).**
  The maintainer decided 2026-09-24: live tests on his workstation run read-only, always, and only
  the fundamentally immovable ones - the Exchange-only tests - run there at all. `AGENTS.md` now
  says so, but today nothing but the run filter enforces it, and the retirement review found two
  gaps a filter cannot close. First, tests that write through the MCP server process (the stdio,
  tier-3 tests) bypass the in-process `StoreWriteAllowlist` entirely. Second, a hand-kept filter
  string is exactly what this repository's history shows drifting. The recommended shape
  (Q74 a+c+d): a trait marking tests that never write, pinned by CI; a workstation machine profile
  whose write allowlist refuses EVERY store, hub included, so an in-process write throws; the test
  client refusing to call any write-capable MCP tool under that profile, so an out-of-process write
  is refused before it is sent; and per-population declarations replacing Production/Portable.
  **Waiting on:** the store-list split and the other Q69 work landing, since they touch the same
  test infrastructure, and the maintainer's go on Q74. Until then no write-capable live test may be
  started on the workstation at all.

- [ ] **Restore the installed MCP server — it is deliberately disabled right now.**
  On 2026-08-16, while developing the COM-host work, the installed executable was moved
  aside so that no Claude Code session could start a stale build and re-activate Outlook
  behind the tests. **Until this is done, every Claude Code session fails to start
  `outlookai`** — that is expected, not a fault.

  Current state on the affected machine:
  - `%LOCALAPPDATA%\OutlookAI\Setup\McpServer\OutlookAI.McpServer.exe` — **absent**
  - `%LOCALAPPDATA%\OutlookAI\Setup\McpServer\OutlookAI.McpServer.exe.disabled` — the old
    **v3.0.1.321** binary, kept only so the move was reversible

  Steps, in this order:
  - [ ] Cut the release first (the intent is to restore to the NEW version, not to move
        the old binary back). Version bump is a judgement call; the reading at the time
        was **minor** (3.1 → 3.2): the architecture changed and tool failures now set MCP
        `isError`, which is wire-visible to clients, but no tool name, parameter or
        success payload changed.
  - [ ] Install that release, so the executable exists again at the registered path.
        The registration in `~/.claude.json` still points at
        `${LOCALAPPDATA}/OutlookAI/Setup/McpServer/OutlookAI.McpServer.exe`, so nothing
        needs re-registering — the file simply has to be there.
  - [ ] **Install BEFORE restarting Claude Code sessions.** A session started while the
        exe is missing keeps a dead server registration for its whole lifetime.
  - [ ] Delete the leftover `OutlookAI.McpServer.exe.disabled`. The installer will not
        remove it: its `[Files]` rule only copies `publish\*` and never cleans unknown
        files, so it would linger and confuse the next person to look in that folder.
  - [ ] Verify: a fresh Claude Code session starts the server, and `outlook_health`
        reports the new version — the report carries `runningFrom`, which shows plainly
        which build is actually live.

  Worth knowing for the upgrade itself: the installer now stops **both**
  `OutlookAI.McpServer.exe` and `OutlookAI.ComHost.exe` (child first) before replacing
  files. That gap was fixed in the same work — an in-place upgrade will not leave a stale
  COM host holding its own image open.

- [ ] **What still stops a rebuilder rebuilding the test VM from this repository alone.**
  `Testbed/` is the entry point and holds the runnable half - parameter set, host and guest
  scripts, the settings template, the credential contract - and `.github/scripts/check-testbed-references.ps1`
  fails the build when a document names something the repository does not contain. The corpus
  parameters are now recorded and verified: **`vm2` / seed `7777` / anchor `2026-08-19` /
  20,000 items, default shape**, recovered from the manifest header on the guest and confirmed by
  re-running `corpus-plan`, which reproduced the per-folder and seven-day counts the measurement
  docs quote. Every doc that used `vm1 / 4242 / 2026-08-01 / 40000` was quoting an EXAMPLE.

  What is left, in the order it blocks a rebuild:

  - [ ] **Answer the open questions in `Testbed/README.md` section 6.** They are the facts that are
        genuinely not recorded anywhere - Hyper-V spec, Windows edition, Office version and bitness,
        which Outlook profile is default and how the switch is automated, whether the three-store
        layout or the mail sink exist at all. Each needs the VM or the maintainer; none can be
        derived from the repository.

        **Two corrections, 2026-09-15, because this line had drifted from the section it points at.**
        (a) It said **eleven** questions; section 6 now numbers **16** items - 13 questions plus 3
        things nobody can put in a repository - and several carry their own "half-answered" notes.
        Quote the section, not this count. (b) **"The second Windows account" is no longer one of
        them.** Section 1.1 of the runbook used to need two Windows logons per machine, because
        Windows Search indexes a `mapi16://{SID}/` scope per ACCOUNT; the build is now two GUESTS
        (`OutlookAI-Indexed` / `OutlookAI-Unindexed`), so index state is a property of the machine
        and Indexing Options controls it unambiguously (`49e563e`). Stated carefully, because these
        are different facts and only the second happened: the per-account index assumption was NOT
        disproved - the design stopped depending on it, which also retired the riskiest unverified
        assumption in the whole layout.
  - [x] **CLOSED 2026-09-24 - answered, and then superseded.** Answered 2026-09-15 in
        `Testbed/README.md` question 11: yes, smtp4dev serves POP3 from 3.11.0. Superseded
        2026-09-24: the guests' sink is **Inbucket 3.1.1**, not smtp4dev, chosen because its POP3
        accepts a login with no password and shows each login only its own mailbox (the
        maintainer asked for a ready-made open-source tool; `Testbed/MEDIA.md`, "The mail sink").
        **Both follow-ups are settled too, 2026-09-24 on `OutlookAI-Unindexed`:**
        `Testbed/guest/Install-MailSink.ps1` reported `SINK-READY` at its first `-Execute` and again
        after a graceful restart (the sink started 7 s after boot); and Outlook holding no stored
        POP3 password PROMPTS and never connects, so `Testbed/guest/New-TierProfile.ps1
        -StoreSinkPassword -Execute` now stores one - proven by the sink's debug log
        (`read USER tier`, `read PASS any-value`) - `Docs/live-tier-on-the-vm.md` section 2.7. The
        original item follows.

        **Settle whether smtp4dev serves POP3 at all.** The runbook specifies POP3 on 110 and a
        POP3 dummy account, and `MailSinkSettings.RetrievePort` documents itself as POP3, but
        smtp4dev v3 is usually described as SMTP plus **IMAP**. If it is IMAP-only the sink
        section is wrong in a way that surfaces only as mail sitting in a sink nobody can retrieve
        from. Question 11 in `Testbed/README.md`.

        **STILL OPEN, and today's POP3 work does NOT answer it - noted 2026-09-15 because the two
        are easy to confuse.** What was settled is the CLIENT half: the tier profile's account is
        created by script as `AccountType=2` (POP3) with its delivery store bound and its Drafts
        folder resolving. That is Outlook's side of the wire and it says nothing about what is
        listening on port 110. This question is about the SERVER half, and it is unchanged. It is
        also now the smaller half of a smaller problem: only **one** live method genuinely needs
        mail to travel and arrive (see the transport correction in
        `Docs/vm-coverage-analysis.md`), so if smtp4dev turns out to be IMAP-only the choice is
        between an IMAP dummy account, a different sink, and leaving that one test to the real
        profile.
  - [x] **CLOSED 2026-09-24 - answered by construction, and measured.** ~~Resolve how a built
        server exe reaches the path tier 3 expects on the guest.~~ A guest that builds the suite
        bakes the path into ITS OWN tree, where the same build has just put the exe - the answer
        `Testbed/guest/Install-DotnetSdk.ps1`'s banner predicted. Measured on `OutlookAI-Unindexed`
        at `TEST-READY` (`Docs/live-tier-on-the-vm.md` section 4.1, step 7): the guest-built test
        assembly carries `McpServerExePath` =
        `C:\OutlookAI-Q5\src\McpServer\OutlookAI.McpServer\bin\Release\net10.0-windows\OutlookAI.McpServer.exe`,
        and that file exists. The staged `C:\OutlookAI-Q5\server\` stays the measurement driver's
        server; the two no longer need to be the same path. Question 12.
        Was: the path is baked in as `AssemblyMetadata("McpServerExePath")` and points into the
        repository's `bin` tree; the guest had no SDK, so nothing put a binary there.
  - [ ] **Rebuild the fixture populations with generator v2 on a guest, and run the hub rebuild
        once (2026-09-24).** v1's build on `OutlookAI-Unindexed` was not clean (runbook §4.1 step 6).
        **v2 PROBED there 2026-09-27, NOT BUILT** (runbook §4.1a, `CP-14A-POPULATIONS-V2-PROBED`):
        `PostAsNote` keeps its first save in a non-default store (`InPlaceReceived` does not, and is
        retired), the owner resolves, and the dates and enrichment verify - but the undated items
        refuse, which blocks the hub and the bystander on both guests. Waits on the item below.
  - [ ] **Decide how the populations get rows with no received date** - runbook §3b, "The undated
        kinds are dated in a PST": an appointment, a contact or a task saved into a PST carries
        PR_MESSAGE_DELIVERY_TIME (the store's own table agrees) and Outlook refuses to delete it.
        Five directions; (a) defer the undated items now, with (e) a read-only index count as the
        follow-up, recommended.
  - [x] **Give the identity store a real, designated Inbox - decided (a) 2026-09-27 (Q87), measured
        and BUILT on `OutlookAI-Unindexed` the same day** (runbook §2.8b first box, §4.1b;
        `CP-10B-IDENTITY-REAL-INBOX`): minted by `OUTLOOK.EXE /PIM`, scripted as
        `Add-IdentityAccount.ps1 -Phase Mint` / `-Phase CaptureMint`; CaptureStore passes from the
        tier profile, Verify says the account delivers into `Inbox`. The display names at each stage
        are recorded there for Q92.
  - [x] **Rebuild `OutlookAI-Indexed`'s identity account the same way** - done 2026-09-27 from
        `CP-08B-RESTORED-BEFORE-IDENTITY` on master `af56efc` (runbook §4.2b; `CP-09C-IDENTITY-REAL-INBOX`
        to `CP-15C-SIGNATURE-SUITE-STAGED`): Verify says the account delivers into `Inbox` (node
        0x8082); the guest `INDEXED` again, 20,059 rows, the identity store filed as
        `identity@vm.invalid($be889d8b)`; the sink, the add-in, the signature on the POP3 account's own
        entry and the suite (`TEST-READY`, 3,105 tests) redone. `Set-OutlookProgrammaticAccess.ps1` has
        to run BEFORE the route there - without it CaptureStore blocked behind the guard prompt.
  - [x] **Put the identity account's signature back on `OutlookAI-Unindexed`** - done 2026-09-27
        with the fixed server from `af56efc`, at `RunLevel Limited` against an unelevated Outlook:
        `New Signature` = `Identity` on the POP3 account's own entry and nowhere else, read back by
        the product (runbook §4.1c; `CP-11B-SIGNATURE-SDK-SUITE`).
  - [ ] **Run `Testbed/guest/Measure-SweepCost.ps1` once.** It is the reconstruction of
        `Docs/v3-probes/soakfix13-probe-sweep-cost.ps1`, which is gitignored and gone with its
        scratch directory. Written from the shipped `SweepFolder` source, read-only by
        construction, and **never executed** - the banner says so and should be replaced with what
        it actually did.
  - [ ] **Fold the recovered facts into `Docs/live-tier-on-the-vm.md`.** Its section 8 lists ~20
        open items; the corpus parameters (item 15), the PST path and display name (item 11), the
        scheduled-task recipe (item 10) and how results leave the guest (item 13) are now answered
        elsewhere in the repository, and its worked examples still use the `vm1` corpus.
  - [ ] **The history rewrite for the leaked guest password is still outstanding.** The value is
        dead - rotated 2026-08-24, and the current one is provably absent from HEAD and from every
        commit - but the old username-and-password line remains reachable in history from
        `d499bf1` to `54ecd26^`. Tracked in `Docs/autonomous-session-log.md`; noted here because a
        rebuilder reading the testbed docs will find the reference to it.

- [ ] **Residual questions from the 2026-08-19/20 atomicity-claims sweep.** All 31 claims of
  non-effect were enumerated, 16 were wrong and all 16 are fixed (`Docs/completeness-gaps.md`
  section 7b, T1 `AtomicityClaimsTests`). These are the things reading could not settle, and the
  two wrinkles beside the send path that are NOT the audited defect.

  - [ ] **Which HRESULTs Outlook actually raises from `MailItem.Delete()`, `Move()` and
        `Display()` when the RPC channel breaks mid-call.** The may-or-may-not reading of
        `RPC_S_CALL_FAILED` is documented and is this repo's own stated basis for the retry
        classification, but whether these three calls produce it in practice is unmeasured. It
        decides whether the unknown-outcome wording on those three paths describes a rare event or
        a theoretical one. **The wording was deliberately fixed WITHOUT waiting for it**, on the
        maintainer's reasoning: a claim about what did not happen should not rest on an unmeasured
        probability. Measurable on the VM with `OUTLOOKAI_COMHOST_FAULT` plus a read afterwards.
  - [ ] **Whether a MUTATING response can actually exceed the 64 MB frame.** Row J8's verdict is
        "false by construction": `ComDraftUpdateResult` and `ComDraftCreateResult` carry no body,
        only recipients and attachment metadata, and no realistic 64 MB case could be constructed
        by reading - a recipient count in the hundreds of thousands would be needed. The serialised
        size of a `ComDraftUpdateResult` is measured nowhere. The fix is one `if` either way, so
        this is a curiosity rather than a blocker.
  - [ ] **Whether `TryDiscardDraft` can reach its catch-all through a NON-`IsComCallFailure`
        exception after `Delete()`.** A `NullReferenceException` or `InvalidOperationException`
        from `collection.Count` or the indexer inside `TryFindDiscardedCopy` would escape
        `_runner.Run` entirely rather than becoming `com_failure`, and what `PumpedStaRunner` does
        with such an escape was not established. It changes which message the caller gets, not
        whether the delete happened.
  - [ ] **Whether soft-deleted drafts actually survive on the maintainer's profile.** The discard
        fix leans on recoverability from Deleted Items. Outlook's "empty Deleted Items on exit"
        option and Exchange retention tags can both remove the item, and neither is visible from
        this codebase. The message says to look in Deleted Items, which is right in either case;
        what is unknown is how often looking will find anything.
  - [ ] **`send` catches `TimeoutException` only** - noted by the audit and NOT part of the defect
        it was auditing, so deliberately left alone in that pass. A child that dies for any other
        reason raises `ComHostUnavailableException`, which is not a `TimeoutException`, so that
        path is saved by `ComHostSupervisor.DescribeInterruption` instead. The outcome is right by
        a different route rather than by this `catch`, which means the send path's own
        `send_outcome_unknown` audit line is NOT written for it. Worth widening the filter, or at
        least writing down that the audit line is conditional on which way the child died.
  - [ ] **`SendUsingAccount` is written to the user's draft before the identity readback and is
        never restored.** The "Nothing was sent" claims stay true, and the messages now SAY the pin
        may have been rewritten (rows 9 and 10) - but saying so is a smaller fix than restoring it.
        Restoring needs the previous value captured before the putref and put back on every failure
        path, which is one more mutating call on a path that is currently refusing to mutate
        anything, so it wants a decision rather than a quiet fix.
  - [ ] **Seven decision lines from this pass are provably unguarded, established by mutation
        rather than assumed.** Each was reverted, built, run against the whole non-live suite and
        restored; 30 of 37 were caught, and eight of those thirty only after the gap they exposed
        was closed with a new test. The full table is in `tmp-aitrace/mutation-table.md`.
        - **Five live in `OutlookComSession`, behind a COM call no non-live test can execute**,
          which is the same class as `sortApplied` and the attachment-plan execution already
          recorded above: the saved-draft id being published on the failure path and re-read after
          the relocate (row 5's COM half), `TryMoveItemToPath` reporting created folders on the
          failure path (row 6's COM half), `TrySaveAttachment` reporting the attempted path, and
          the size read being best-effort (row 11's two halves). Every T1 test substitutes the
          session, so a test can only prove that the SERVICE layer uses what it is given. What
          each is worth is not in doubt - the shapes are read off the code - but they are
          unexercised until a live run. The cheap substitute is the one already used elsewhere: a
          temporary build that forces the branch.
        - **`CompleteMove`'s audit-failure branch** (`Ok=false` over an item that MOVED, reported
          as `outcome: applied`) needs `AuditLog.Append` to FAIL, and it writes to
          `%LOCALAPPDATA%\OutlookAI` through a path that is not injectable. `AppendTo` takes a
          directory and is used by `AuditLogTests`; wiring the service layer to it would make this
          reachable, and is a bigger change than the row it guards.
        - **The supervisor's own wiring for the interrupted-request outcome** needs a child that
          dies while holding a request. Both ends are pinned separately - the value
          (`MutationOutcome.ForInterrupted`) and the carrier
          (`ComHostUnavailableException.Outcome`) - so what is unguarded is the line that joins
          them.

  - [ ] **The `outcome` field is not consumed by anything yet.** It is additive and null-omitted,
        the tool descriptions teach it, and T1 asserts a `com_failure` never carries `unchanged` -
        but no agent behaviour depends on it, so its value is currently "the claim is testable"
        rather than "the claim is acted on". If it turns out nothing ever branches on it, the
        honest conclusion is that the prose was the whole fix and the field is cost.

- [ ] **Residual gaps left by the 2026-08-19 timeout pass.** The values, the three inventory
  defects, the graceful sweep expiry and the kill work all landed; these did not, and each one
  is written down because a mutation check proved it unguarded rather than because it was
  guessed at.

  - [ ] **Nothing in the non-live tier notices if `ComGateway`'s budget overload goes back to
        being a pass-through.** Reverting `BudgetedSessionProxy.Wrap(session, budget)` to
        `session` leaves all 1,887 tests green. The MECHANISM is pinned (T1
        `InProcessBudgetTests` drives the proxy directly, and removing its dispatch check
        fails); the WIRING is not, because exercising it needs a real COM session. The live
        tier is where it is exercised, which is the tier that had no budget at all until this
        pass. Options: accept and rely on T2; add `InternalsVisibleTo` to `OutlookAI.Core` and
        pin the wiring through an internal seam; or a structural IL assertion, which is
        fragile and unlike anything else here.
  - [x] **Same for `ComHostSupervisor.CleanExitGraceMilliseconds`.** ~~Replacing the
        `WaitForExit(250)` with a no-op leaves the suite green.~~ Closed by
        `T3/ComHostSupervisionCiTests.OnAnOrderlyShutdown_TheComHostIsAskedToLeave_NotTerminated`,
        which gives the child a measurable cost of exit
        (`OUTLOOKAI_COMHOST_EXIT_DELAY_MS`) and times the server's shutdown. Replacing the
        wait with a no-op now fails, as does reverting the shutdown grace to the replacement
        grace, as does removing `Program`'s release call. What is STILL unpinned is the half
        that needs Outlook: whether the child's exit path actually releases anything. That
        is a live-tier test and nobody has written it.
  - [ ] **The grace values themselves are unmeasured.** `CleanExitGraceMilliseconds` (250)
        and `ShutdownExitGraceMilliseconds` (2000) are judgements: nobody has timed how long
        `OutlookComSession.Dispose` takes against a real Outlook, so nobody knows whether
        2000 ms is generous or short. Measuring it needs a live-tier run that times the
        child's exit with a session attached. A wrong value degrades to today's behaviour
        (the child is terminated and releases nothing), which is why it shipped unmeasured.
  - [ ] **`MailService.SearchIndexTimeoutSeconds` is pinned only from above.** T1 asserts it
        never exceeds `OleDbIndexClient.DefaultCommandTimeoutSeconds`, so reverting 60 to 15
        fails nothing. A lower bound would need a measurement constant for "how long a
        statement on a saturated indexer legitimately takes", and no such measurement exists.
  - [ ] **`T3/McpStdioClient` still has one budget for a whole session.** One
        `CancellationTokenSource` bounds every read and write for the client's lifetime, so it
        is a session budget masquerading as a per-call one. The exhaustive-scan live test now
        passes an explicitly derived budget, which is the case that would have broken first;
        the general split (session budget plus a per-`RoundTripAsync` budget, both named)
        is still open. Raising the DEFAULT is deliberately not the fix - it is CI's only
        safety net against a hung stdio test, and CI's job timeout is 20 minutes.
  - [x] **DONE (decision 55) - `T2/LiveAttachmentKindRecallTests` bounds its poll statement, and an
        expired one costs one poll rather than the run.** The maintainer chose (b). The three
        numbers now live in `T2/SeededCrawlPoll` with the arithmetic that ties them together -
        90 s wait, 5 s gap, **15 s statement bound**, and a pin that the budget still affords four
        polls when every statement runs to the bound. The old default was
        `OleDbIndexClient.DefaultCommandTimeoutSeconds` = 60 s against a 90 s wait, so one slow
        statement spent two thirds of the budget and the probe then printed "the gatherer had not
        crawled it" - the indexer blamed for a statement running out.

        **The exception type does not in fact depend on which client was selected, and that is how
        the catch stayed narrow.** `IndexClientFactory.CreateAuto` returns one of exactly two
        implementations, and only `OleDbIndexClient` applies `commandTimeoutSeconds` at all -
        `AdodbIndexClient` takes the argument and never reads it. So a bound can only exist, and
        only expire, on the OleDb path, where the failure is `System.Data.OleDb.OleDbException`
        (the type `CreateAuto`'s own filter names first around the same `ExecuteRows` call). The
        late-bound `COMException` this item worried about cannot be a bound expiring, because on
        that client there is no bound; `SeededCrawlPoll.BoundIsHonoured` says so in code and the
        classifier refuses to call anything on that provider a lost poll.

        **Narrowed a second time, by TIME rather than by HRESULT.** A statement the caller bounded
        at 15 s which failed only after running ~15 s is the bound firing, whatever number the
        provider chose; one that failed in a second is a fault and still fails the test. Choosing
        on the error code would have meant guessing whether Search.CollatorDSO returns
        `DB_E_ABORTLIMITREACHED` or `DB_E_CANCELED`, and a wrong guess there fails OPEN - the
        swallow-everything shape the fix exists to avoid.

        **And the reporting half, which is the bug as a person meets it.** A wait that lost polls
        did not give the gatherer the time the old sentence claimed, and a wait that lost EVERY
        poll never asked the index at all: that outcome now prints the repository's `PROVED
        NOTHING:` line and explicitly does not name the gatherer. 16 pins in
        `T1/SeededCrawlPollTests`, including a source-level one that the live probe still passes
        the bound and still catches narrowly - both are one-character edits that compile.

        **Still unmeasured, and stated rather than assumed:** whether Search.CollatorDSO honours
        `DBPROP_COMMANDTIMEOUT` at all. If it ignores it the bound never fires and the behaviour is
        exactly today's - the change degrades to a no-op rather than to something wrong - and the
        per-run poll accounting is what will settle it, since a run that loses polls is a run where
        the bound demonstrably fired.
  - [ ] **Claude Code's 30-minute stdio idle abort is now the nearest client-side limit, and
        nobody owns it.** A 600 s exhaustive scan is 600 s of complete silence on the pipe -
        this server sends no progress notifications. It fits (600 s < 1800 s idle < the
        ~27.8 h per-call hard ceiling), but the idle limit is a client default nobody here
        chose, no test watches it, and a user who sets a per-server `timeout` in `.mcp.json`
        for a sensible reason will land far below 600 s. Re-measure instruction: `grep -a` the
        shipped `~/.local/share/claude/versions/<ver>` binary for
        `CLAUDE_CODE_MCP_TOOL_IDLE_TIMEOUT` and resolve the stdio branch's constant.
  - [ ] **The graceful sweep expiry has never fired against real mail.** It is pinned at both
        ends in T1 - the pure boundary (`OutlookComSession.SweepBudgetSpent`) and the whole
        reporting chain from `ComSweepResult` to the advice sentence - but the walk that stops
        exists only over live COM folders. With the budget now at 165 s inner / 180 s outer and
        a measured whole-profile sweep of ~60 s, it should never fire in ordinary use, which is
        the point and also the reason it will stay unexercised.

- [ ] **Residual gaps left by the 2026-08-19 re-entrant `update_draft` pass.** The intent record,
  the idempotence key, the attachment reconciler and the add-before-remove reorder all landed and
  are pinned in T1 `DraftUpdateReentrancyTests`. These did not, and each is here because a mutation
  check proved it unguarded rather than because it was guessed at.

  - [ ] **The attachment enumeration guard is provably unguarded** (mutation M15, 2026-08-19):
        making `TryUpdateDraft` enumerate the draft's attachments even when the request touches
        none leaves all 1,921 tests green. It is a cost guard - one COM call per attachment on
        every body-only revision - with no observable payload, so nothing outside a live profile
        can see it. Options: accept and rely on T2; or count contract-level COM calls in a live
        fixture, which nothing does today.
  - [ ] **The COM-side EXECUTION of the plan is unguarded by any non-live test.** `DraftAttachmentPlan`
        is pinned state by state, and the two decisions the COM sequence makes were lifted out so they
        could be reverted (`BuildForAttempt`, `ComDraftUpdateResume.ThreadIndexFor`). What no T1 can
        reach is `RemoveAttachments` deleting the N lowest-indexed instances of a name, and the fact
        that additions now run before removals - both are `dynamic` COM against a live
        `Attachments` collection. Reversing the order back leaves the suite green. T2
        `LiveUpdateDiscardTests` is where it would be exercised; extending it to assert the ORDER
        needs a way to observe a mid-sequence state, which nothing has today.
  - [x] **DONE (2026-08-20) - `discard_draft`'s `com_failure` no longer claims "Nothing was
        changed".** Fixed as part of the full atomicity sweep below. **The reason recorded here was
        wrong and is corrected rather than inherited:** this entry said the post-delete re-locate
        reaches the catch-all. It does not - `TryFindDiscardedCopy` has its own
        `catch when (IsComCallFailure(ex))` covering all six COM-failure types the session
        recognises, so that route is closed, and between `Delete()` and the return there is nothing
        but a null check and a managed constructor. The route that IS open is `Delete()` itself,
        sitting bare in `TryDiscardDraft`'s outer `try`, whose disconnect family includes
        `RPC_S_CALL_FAILED` - which this repository already documents as MAY OR MAY NOT have
        executed on the server. One mutating call with that semantic is enough, and it is a stronger
        argument than the one it replaces because it does not depend on a second failure after the
        first.
  - [ ] **Nothing verifies that an interrupted attempt's partial writes are DURABLE.** The whole
        design is deliberately indifferent to it - it converges on the end state from whatever the
        draft is observed to hold - but the question is still unanswered and worth answering, because
        it decides how often the resume does anything at all. Whether Outlook keeps an unsaved
        `Attachments.Add` / `Attachment.Delete` when the automation client dies is undocumented by
        Microsoft (`tmp-aitrace/kill-safety.md` section 2.3). Measurable on the dev machine with
        `OUTLOOKAI_COMHOST_FAULT=hang:TryUpdateDraft` plus a read of the draft afterwards.
  - [ ] **The gap map's remaining line-number citations are stale.** Checked 2026-08-19: all nine
        `OutlookComSession.cs` references had drifted (converted to symbols in this pass), and the
        `MailService.cs`, `MailModels.cs` and `OutlookTools.cs` ones are stale too - `MailService.cs:220`
        lands in an unrelated comment, `:612` and `:3995` on bare `</summary>` lines. Convert each as
        its row is next touched; a stale number reads as evidence and points the next reader at
        unrelated code.

- [x] **DONE (2026-08-18) - Audit the codebase for other timers and time-based behaviour.**
  The sweep is finished. The three halves, and what each one turned up:

  - **Add-in (`Services\`, `TaskPane\`, root `*.cs`) - clean, and was already clean.**
    `UpdateService` measures "checked 4m ago" from the process-lifetime `Stopwatch`
    (`_sinceStart` / `_checkedAtMs`); `AITaskPane`'s debug-click window is a `Stopwatch`.
    The three remaining wall-clock reads are ABSOLUTE INSTANTS and are correct as they are:
    `UpdateService.LastChecked`, the debug log's `HH:mm:ss` stamps, and the `LastReconcileUtc`
    stamps written by `McpRegistrationService` and `OutlookTuningService` - which are only
    ever displayed, never subtracted from anything. The WinForms `Timer`s
    (`_versionTimer` x2, `McpRegistrationPrompt`) count ticks, not clock time, and are all
    stopped and disposed.
  - **MCP server (`Core\`, `ComHost\`, `McpServer\`, `RemediationTools\`) - clean, and
    already documented.** Six TTLs went to `MonotonicClock` earlier; the five wall-clock
    reads left are absolute on both sides (`AuditLog` line stamps, `SignatureManager` backup
    filenames, `IndexSearchService`'s staleness "as of", `MailService`'s `baseGapStart` DASL
    base, `OutlookComSession`'s temp-file purge against `File.GetLastWriteTimeUtc`). The COM
    host's supervision, breaker and deadline paths hold no `DateTime` at all -
    `Stopwatch.GetTimestamp` throughout. Row in `Docs/magic-numbers.md`.
  - **Live test tier (`T2\`, `T3\`) - THIS is where the defect still lived, and it is now
    fixed.** Thirteen polling loops measured their own timeout as
    `DateTime deadline = DateTime.UtcNow + timeout; while (DateTime.UtcNow < deadline)`, with
    waits of 10 s to 240 s each - including every "wait for the mail to come back" and the
    cleanup loop that decides a mailbox is free of test artifacts. A backwards clock jump
    lengthens all of them by the size of the jump, which on this suite is indistinguishable
    from the hang that already cost a night; a forwards jump ends the artifact-cleanup loop
    with tagged items still in a real mailbox. All thirteen now use `T2/LiveWaitBudget`
    (`Stopwatch.GetTimestamp`). Four hardcoded `180`/`120` second literals became named
    constants that the timeout MESSAGES are built from, which is the same defect
    `LiveSweepScopeTests` had already been bitten by.
  - **Drift guard:** `T1/LiveTierClockDriftTests` scans every `T2`/`T3` source for the shape
    and fails on the fourteenth copy. It asserts that it found files to scan and that its own
    detector still recognises the exact lines it replaced, so it cannot silently switch off.

  What is deliberately still on the wall clock in the live tier, and why: the send instant
  returned by `LiveOutlookTestMailer.SendSelfMail` and its equivalent in
  `Phase5LiveMcpToolShapeTests` (both become DASL sweep-window bases compared against
  Outlook's own `DateReceived`), the `ReceivedOnOrAfterUtc` filters, and the screenshot
  filenames. Each is commented in place.

  ~~The update poll above was found by accident while adding the manual check; nothing has
  ever looked at the set as a whole. Worth one pass to find polls that should be events,
  intervals that no longer match what they wait for, and anything that assumes wall-clock
  time moves forward smoothly.~~

  Known starting points — not a complete list, which is the point of the audit:
  - `Services/UpdateService.cs` — the 10-minute `System.Threading.Timer` poll, the 5-minute
    `HttpClient.Timeout`, and the `Get-Process outlook | Wait-Process; Start-Sleep -Seconds 2`
    in the handed-off installer script.
  - `McpServer/` — the COM-host supervision and health paths carry several timeouts and
    back-off intervals (the wedged-Outlook work added re-check and cool-down periods).

  Still open from the original list, and NOT covered by the clock sweep: the installer
  hand-off script's `Get-Process outlook | Wait-Process; Start-Sleep -Seconds 2` still waits
  a fixed grace period rather than for a condition, and nobody has revisited the 5-minute API
  timeout against what it actually waits for. Those are interval-choice questions, not
  clock-correctness ones.

  The update poll's SCHEDULE was decided on 2026-08-24 and is no longer open: the first check
  waits 30 s instead of firing inside add-in load, and three consecutive unreachable-server
  failures start a doubling backoff capped at two hours, with a `NetworkChange` rising edge and
  the manual check as the two fast recovery paths (`Services/UpdatePollSchedule.cs`, pinned by
  T1 `UpdatePollScheduleTests`). **The 10-minute base interval itself did not change and was not
  the question** - what was open was firing at zero and never backing off.

- [ ] **Live tier: an aborted run leaves artifacts behind. Read this before the next live run.**
      (2026-08-18, ~03:00-03:45)

      **THE HANG HALF OF THIS ENTRY IS SUPERSEDED - see the `RESOLVED 2026-08-18 11:45` entry
      immediately below it.** The live tier was never hanging: the full tier takes 26.8 minutes and
      passed 107/107 under `--blame-hang`, and both "hangs" were healthy runs killed early. Read
      everything below about a reproducible fixture-setup hang as the mistaken diagnosis it was;
      the lesson that survives is the one that entry states - never diagnose a live-tier hang
      without `--logger "console;verbosity=normal"`, because a passing run and a wedged one produce
      byte-identical output at default verbosity.

      **What keeps this entry OPEN is the artifact residue and the rule around it**, neither of
      which the resolution touched: 7 tagged items were left in a real mailbox because an aborted
      run has no teardown sweep, and whether the next successful live run has since swept them is
      not knowable from this repository. **Verify the mailbox is clean as part of the next live
      run** rather than assuming the sweep already happened. Noted 2026-09-15.

  **State left on the machine:** 7 items tagged `[OutlookAI-McpTest]` remain in the
  `bystander@exchange-vm.invalid` hub - **6 in Drafts, 1 in Outbox** - found by a read-only `search` after
  the run was stopped. They are inert: drafts sit there, and the Outbox item is a self-addressed
  test seed, so the worst case is a test mail arriving in the test mailbox. **The next successful
  live run's post-run sweep covers Drafts and Outbox and will delete them** - that is the
  sanctioned cleanup path and it needs no special handling. They were NOT removed by hand: the
  shipped tools cannot (`discard_draft` only touches drafts from its own session, `move_mail`
  refuses Outbox and Deleted Items), and the safety envelope forbids ad-hoc deletion.

  **What happened.** `LiveDisconnectRecoveryTests.OutlookExit_ReleasesHeldRefsInBackground_
  HealthProbes_GatewayReattaches` ran for **22.5 minutes** and was still going. Outlook had been
  quit and restarted (uptime confirmed it), so the test got past the exit it drives and then
  waited on a condition that never became true. The run was stopped rather than left overnight.
  Stopping it is what left the artifacts: the teardown sweep never ran. **That is the lesson worth
  keeping - an aborted live run has no sweep, so the mailbox state it leaves is whatever the last
  test created.**

  **Then the cleanup attempt hung too.** A short subset (`FullyQualifiedName~LiveSweepScope`,
  about a minute earlier the same night) sat for **10 minutes at fixture setup**, before any test
  ran and without ever spawning a COM host. So the second hang is in the fixture's own COM path,
  not in the disconnect test.

  **What is NOT yet known, and should not be guessed at:** whether either hang is a regression
  from that night's work (the coverage attribution, per-store staleness scoping, the not-needed
  sweep verdict, the DASL date fix) or fallout from Outlook's automation being left in a bad state
  by the first abort. Evidence against a regression: the same fixture ran clean at 106/107 earlier
  that night, after the budget-composition work. Evidence for caution: nothing else changed on the
  machine, and the second hang is in a path the first abort could plausibly have poisoned.

  **UPDATE, 04:40 - the fixture-setup hang is REPRODUCIBLE.** A third attempt (the full live tier,
  after the disconnect test was given bounds) sat **15 minutes** at `A total of 1 test files
  matched`, again without ever spawning a COM host. Two independent attempts, same symptom, same
  place - so this is not a one-off.

  **What that does and does not tell us.** Outlook has been up continuously since 03:05 UTC, which
  is BEFORE the abort - so the poisoned-COM-state hypothesis is still the leading one and is NOT
  ruled out by the reproduction. What IS ruled out: the disconnect test itself (this run never
  reached any test) and the new bounds (they cannot fire before setup).

  **Why it was not chased further tonight.** Diagnosing it needs Outlook restarted cleanly, and the
  safety envelope allows a graceful quit only when the Outbox is empty - it is not, because of the
  artifacts above. That is a genuine deadlock for an unattended session: the mailbox cannot be swept
  without a live run, the live run needs a clean COM state, and the clean COM state needs a restart
  the Outbox forbids. It needs a human at the machine, which is where it now sits.

  **Suggested first step, in this order:** close Outlook by hand (or let it send the one Outbox
  item, then close it), start it fresh, then run the short subset alone. If it passes, both hangs
  were abort fallout and the sweep will clear the artifacts on the next full run. If it still hangs
  at fixture setup on a freshly started Outlook, it is a real defect in the COM attach path - and
  the diff to bisect is small, since the tier ran 106/107 clean earlier the same night.

  Diagnostic logs: `C:\Users\<user>\Downloads\tmp-aitrace\live-run4.txt` (the 22-minute test, with
  the long-running-test diagnostics that named it) and `cleanup-sweep.txt` (the fixture-setup hang).

- [x] **RESOLVED 2026-08-18 11:45 - the live tier was never hanging. I misread it, twice.**

  The full tier takes **26.8 minutes** and passes: 107 tests, 107 passed, under
  `--blame-hang --blame-hang-timeout 4m --logger "console;verbosity=normal"`. The two runs called
  hangs on 2026-08-18 (aborted at 10 and 15 minutes) were healthy runs killed early.

  **Both pieces of evidence behind that diagnosis were worthless, and it is worth knowing why:**
  - **Silence.** `dotnet test` at default verbosity prints NOTHING for a passing test. A healthy
    27-minute run and a wedged one produce byte-identical output until the summary.
  - **"No COM host process."** The live fixtures use the IN-PROCESS `ComGateway`, so they never spawn
    `OutlookAI.ComHost.exe` at all. Its absence was normal, and I read it as proof of a stall.

  The cost was not theoretical: aborting the first of those runs skipped the artifact sweep and left
  7 tagged items in a real mailbox, and I then wrote a reproducible-hang finding and a maintainer
  question around a defect that did not exist.

  **What was real, and stays:** the 22.5-minute `LiveDisconnectRecoveryTests` stall on 2026-08-17,
  which the long-running-test diagnostics named. The bounds added to it and the preflight gate are
  both worth having on their own merits - the preflight now reports
  `[preflight] Outlook responsive (0 of 5 UI windows hung)` per collection.

  **Rule for the next person, including me: never diagnose a live-tier hang without
  `--logger "console;verbosity=normal"`.** Run it verbose and read what it is doing before touching
  anything.

- [x] **DONE (2026-08-24) - The tripwire's re-run rung is real, out of process, and cannot end
  in a green run; and the retry bounds are now a property of the MACHINE.** The maintainer's
  two decisions, plus the investigation one of them asked for.

  **1. The re-run driver (`T2\TripwireReRunDriver`).** The ladder's third rung used to return
  `Inconclusive` and print a command for a human. It now performs the experiment:

  - **Out of process, and that is the whole design.** `dotnet test <this project> --no-build
    --filter <the implicated classes>`, started with `CreateNoWindow`, output captured to a log
    beside a marker file. An in-process re-run would re-enter the fixtures that are disposing
    right now, re-take a baseline over a profile mid-teardown, and write to a mailbox at the one
    moment when nothing is left to sweep the artifacts away. A child process shares none of
    that: it is an ordinary, fully guarded live run - its own preflight, census, write
    allowlist, zero-artifact sweep and verification - which is exactly the run the old message
    asked the maintainer to perform by hand.
  - **The child's own tripwire is the oracle, and it answers through a file.** An exit code
    cannot tell "the delta came back" from "an unrelated test failed" or "Outlook was wedged and
    the tier refused", and only the first of those earns the loudest sentence in this
    repository. So the child writes `Clean` or `TripwireFailed` to the path in
    `OUTLOOKAI_TRIPWIRE_RERUN_MARKER`, and the parent classifies `(exit code, marker)`. Exactly
    one combination - exit 0 AND a clean marker - clears anything; every other cell is
    `Reproduced` or `Inconclusive`, and both fail.
  - **Recursion is impossible by construction.** The same variable that tells the child where to
    write is what marks it as a child, and a process that sees it takes
    `TripwireRetryPolicy.WithoutReRuns`. One variable saying two things, because two variables
    could disagree.
  - **60-minute budget, and expiry does NOT kill the child.** Killing a live run mid-flight
    leaves tagged artifacts in a real mailbox with nothing left to sweep them; an abandoned one
    finishes its own teardown. The parent stops waiting, prints the PID and the log path, and
    reports `Inconclusive` - which fails.
  - **Every way it can fail to answer is `Inconclusive`.** No dotnet host, no project file, a
    process that will not start, a filter that names nothing, a missing or corrupt marker: an
    experiment nobody could carry out exonerates nothing.

  **2. `PASSED WITH A SURVIVED DELTA` - a pass for the reader, non-zero for automation.** A
  delta that survived even one re-census was real at two separate readings, so clearing it later
  (at a second census, or because the re-run did not reproduce it) is the one shape in this
  design where a real loss of mail could end as a green run. It now reports
  `PASSED WITH A SURVIVED DELTA` and the run still fails.

  **The distinction is structural, not cosmetic, and it is worth reading how.**
  `TripwireRetryReport.Failed` is DERIVED (`Outcome != Passed`) rather than stored beside the
  outcome, and the private constructor refuses to build a report that says a delta survived AND
  reports a clean pass - both directions. So a survived-delta pass is not "a case somebody
  remembered to fail": it cannot be constructed at all, by any factory or any caller. The line
  that acts on it sits behind a COM census no CI test can execute, so the DECISION was moved out
  into `TripwireRunVerdict.RefusalFor` - pure, pinned by value, with the closed set of ways out
  asserted directly - and the call to it, the exception construction and the throw are read back
  out of the compiled IL.

  **3. The bounds are per machine profile (`TripwireRetryPolicy`).** `Production` keeps 2
  re-censuses / 30 s / 1 re-run. **Every other profile, including any value nobody has
  classified yet, gets `None`: 0/0/0, and the post-run census is the verdict.** The direction is
  chosen on the asymmetry - every retry is a chance to convert a real loss into a pass, so an
  unclassified machine gets the noisier answer and never the weaker one.

  Pinned by 54 new T1 tests (`TripwireReRunDriverTests`) plus the 13 existing ladder tests. No
  COM, no Outlook, no mailbox, no process started by any of them.

  **Mutation check: 17 decision lines reverted, one at a time, and TWO SURVIVED THE FIRST PASS.**
  Both survivors were lines behind something CI cannot execute, and both were fixed by moving
  the decision rather than by adding a cleverer pin:

  - **`if (refusal != null)` in `Verify` became `if (refusal != null && false)` and the entire
    2,125-test suite passed.** The throw was still there, the exception was still constructed,
    the IL pin still read both - and the guard no longer fired. The decision now lives in
    `TripwireRunVerdict.Enforce`, where CI drives all four combinations, and `Verify` has no
    condition of its own; the pin additionally asserts that it does not construct the exception,
    because a throw up there would need a branch to guard it.
  - **Writing the marker path to a differently-named environment variable passed the whole
    suite** - that assignment was inside the process launch, so nothing in CI could reach it,
    and getting it wrong silently re-arms recursion AND leaves the parent with no answer to
    read. The content is decided in the pure `ChildEnvironment` now, pinned by value, and the
    launch is read out of the IL for the call to it.

  A third mutation was REFUSED rather than applied (its anchor line occurred three times), which
  is the harness behaving correctly. After the two fixes, all 17 are killed, every file is
  byte-identical to its pre-mutation state, and the build is clean after the final restore.

  ---

  **THE INVESTIGATION: "can we get the test to be always correct?"** Asked directly by the
  maintainer, and the answer is a qualified YES on the VM, with one thing that must be fixed
  first - and the reasoning behind the question is CONFIRMED IN OUTLINE BUT NOT IN ITS
  STRONGEST FORM.

  **What the tripwire cannot decide, and why.** A before/after reading of a mailbox records that
  an item is gone, never who removed it. That is not a limitation of this implementation; it is
  what MAPI offers. Every retry in the ladder is an attempt to work around it by experiment
  rather than by evidence, so the ambiguity is the thing to remove, not the retries.

  **Was the "enumeration noise" the original message blamed ever real? Mostly NO - and the one
  real case is not what the comment described.** Four candidate sources were checked by reading
  the census:

  1. **A folder table shifting under the walk.** NOT a source of false failures. Three
     independent cross-checks have to agree before a walk is accepted (`WalkFolderItems`): the
     table must return exactly as many rows as `Items.Count` promised, no EntryID may repeat,
     and the count must be unchanged afterwards. Any disagreement abandons the folder to a
     COUNT. A shifting folder therefore produces a weaker reading, never a false one.
  2. **An item's EntryID being reissued.** NOT a source. `RelocationIndex` indexes arrivals
     inside the same folder as well as elsewhere in the store, and matches on the move-stable
     fingerprint first, so a reissued id is exonerated as "filed". It fails only when the
     fingerprint is null, which `CensusTableRow.Fingerprint` documents as the ordinary reading
     for a draft or a report item (no received time).
  3. **A delegate/shared store's folder hierarchy syncing lazily.** REAL, and the only measured
     case: the comment in `StoreCountTripwire.Evaluate` records the same mailbox enumerating 160
     folders in one census and six fewer minutes later, with a real 450-item subfolder absent from the
     second walk and present again afterwards. But it is handled by EXEMPTION, not by retries -
     `lazyHierarchyStores` demotes folder-added/folder-removed to a note for delegate stores -
     and it can only ever produce folder-level noise, never an item-level loss.
  4. **The census's own identity-to-count degradation. REAL, code-visible, and it is a CENSUS
     BUG rather than noise.** See the separate open item below.

  So the sentence "COM enumeration under a busy Outlook is not perfectly repeatable" was never
  supported by a measurement at the item level, and the code actively prevents the failure it
  describes. What the re-census rung actually absorbs is (a) genuine concurrent change by a
  human, a rule, a server policy or a sync during a 27-minute window - a production-only
  accommodation, exactly as the reasoning behind the question supposed - and (b) the
  degradation defect in (4), which should be fixed rather than absorbed.

  **Is the VM free of the something-elses? Almost, and the exceptions are named.** PST stores
  (no server-side retention, no lazy hierarchy, no cached-mode aging), nobody at the keyboard
  during a run, and a loopback sink instead of real transport. Three things qualify it:

  - **The VM DOES have a writer besides the tests: the POP3 dummy account.** Mail really
    arrives during a run. It lands in the delivery store, which the runbook requires to be the
    hub - and the hub is exempt. Even if it were not, the guard keys on DEPARTURES; arrivals
    outside the hub are noted and never failed. So this is safe, but "any count change outside
    the hub is a fault" is not literally true and should be stated as "any count DECREASE".
  - **Outlook itself is a writer.** The Lifecycle collection bounces Outlook, and Outlook's own
    housekeeping (junk filtering at POP3 delivery, empty-Deleted-Items-on-exit, AutoArchive) can
    move items. Deleted Items, Junk and the Sync Issues subtree are already exempt as
    self-pruning - *provided* `GetDefaultFolder` answers for them on a PST, which
    `Docs/live-tier-on-the-vm.md` already flags as unverified. **AutoArchive must be off on the
    VM**, and that is not recorded anywhere.
  - **The suite is allowed to write to the store the tripwire watches.** This is the one that
    breaks the premise, and it is the runbook's own open item 20: `LiveStoreWriteGuard` builds
    `new StoreWriteAllowlist(hub, settings.ExpectedStoreDisplayNames, ...)`, so every watched
    non-hub store - including the VM's bystander, the one store the guard exists to watch - is
    granted draft-create and draft-delete. Until that grant is narrowed, "nothing but the suite
    changes a mailbox here, so any decrease is a fault" is false in the one place it matters.
    **`StoreWriteAllowlist`/`LiveStoreWriteGuard` were left alone deliberately: narrowing the
    grant without a live run to check it is not a trade worth making unsupervised.**
    **CLOSED 2026-08-24 by the bystander declaration below - and closed without narrowing the
    grant**, which two live tests really do use. A store DECLARED a bystander is denied every
    kind of write and the tripwire refuses to run if it is not.

  **Why zero retries on the VM is nevertheless right, today.** Every VM-specific ambiguity above
  is either arrival-shaped (noted, never failed) or already exempted, and the one real hole
  makes the tier fail MORE rather than pass more. Zero retries costs nothing there and removes
  the only mechanism that could turn a real loss into a pass. It is configured that way now, by
  `machineProfile`, with no new settings field to get wrong.

- [x] **DONE (2026-08-24) - The store the count tripwire watches is DECLARED untouchable, and
  the tripwire refuses to run if anything can still write to it.** The guard's premise put back
  without narrowing a grant that two live tests really do use. Closes the bullet above and the
  runbook's open behaviour item 20.

  **The defect.** `LiveStoreWriteGuard.Build` passed `settings.ExpectedStoreDisplayNames` as
  `StoreWriteAllowlist`'s `identityDraftStores`, documented as "stores granted draft+delete for
  the identity tests". The runbook requires the bystander to be listed in
  `expectedStoreDisplayNames` - it has to be, or the census never visits it and the
  `list_accounts` exactness test never counts it - so the one store the guard exists to watch
  was inside that grant. Nothing was writing to it; nothing was stopping anything either, and a
  store the suite MAY write to cannot be evidence of anything.

  **Which tests genuinely need draft+delete outside the hub, read off the tests rather than
  assumed.** Exactly two, and both iterate `LivePhase4Fixture.IdentityAccounts`:
  `LiveDraftTests.IdentityDrafts_BusinessAccounts_RightStore_NeverDisplayed_DeletedImmediately`
  (Q-it2-3a: one tagged, never-displayed draft per business account, deleted immediately, then
  a purge of that store's Deleted Items) and
  `LiveDraftOptionsTests.NewDraft_BusinessAccounts_BodyAboveTheirOwnIntactHtmlSignature` (the A1
  contract against each account's REAL configured signature, which is the whole point of not
  doing it in the hub). Both carry `Requires=MailAccount` + `Requires=MultipleStores`, so
  neither selects onto a PST-only machine. Every other non-hub store reference in T2 is
  read-only - including `LiveMoveArchiveTests`, which names another store only to prove the
  cross-store move is REFUSED. **So the grant is used, and narrowing it is not the fix.**

  **1. A bystander tier in the allowlist (`T2\StoreWriteAllowlist`).** A fourth constructor
  list, denied every `StoreWriteKind`, checked AHEAD of the identity grant - a declaration
  checked after it would never apply to the one store it is written for, since that store is
  normally in both lists. The hub still wins over everything, deliberately: denying the hub
  because somebody mis-declared it would fail a hundred tests far from the mistake, whereas the
  gate below turns it into one refusal that names it. `IdentityAccountsAmong` is on the
  allowlist too, and `LivePhase4Fixture.IdentityAccounts` is now that call rather than "the
  configured primaries that are not the hub" - so the stores those two tests write to and the
  stores they are permitted to write to are one answer from one place.

  **2. The declaration (`bystanderStoreDisplayNames` in the live-test settings).** Naming a
  store there denies it every write, keeps it in `LiveStoreCountTripwire.WatchedStores`
  (unioned in, so the declaration is sufficient on its own) and takes it out of the identity
  accounts. A Production profile needs none: its delegate/shared mailboxes are already denied
  and already watched, so they are bystanders in fact. It is the PST machines, where every
  store is a primary, that have to say so. `Testbed/live-test-settings.example.json` declares
  the VM's `OutlookAI Bystander`.

  **3. The refusal (`T2\StoreCountTripwire` - `TripwireWatchSoundness`).**
  `EnsureBaseline` refuses the live tier when a declared bystander is writable under the
  allowlist, or is not in the watched set. Three answers derived independently from one
  settings object - the watched list, the allowlist, the declaration - so it is a comparison
  rather than a restatement, and it fires on the pre-fix shape, on the hub named as its own
  bystander, and on any future reordering that lets the grant outrank the declaration. It runs
  **ahead of `LiveOutlookPreflight`**, which is what puts it inside CI's reach: with nothing
  touching COM before it, a T1 test hands `EnsureBaseline` a contradictory settings object and
  sees the refusal on a runner with no Outlook and no settings file. That ordering is itself
  pinned, with the liveness override forced to `Hung` so a reversal fails the test instead of
  reaching a real profile.

  Every run now also prints `[tripwire] watch soundness: N declared bystander(s), M store(s)
  this census can fail on, K watched store(s) the suite may still write to`. M being zero is a
  REFUSAL as of the follow-up below; it warned and proceeded when this landed.

  **What is deliberately NOT changed.** The identity-draft grant itself: the two tests above
  need it, and it is a live run that would confirm anything further.

  Pinned by 21 new T1 tests (`T1\TripwireBystanderStoreTests`), including the JSON round trip
  of the new key. 2349 -> 2370 `Category!=Live` tests, 0 failures. **No live run:** the
  maintainer runs those; nothing here touched Outlook or a mailbox.

  **Mutation-verified, serial, 14 mutants: 12 killed, 2 EQUIVALENT.** The four the brief named -
  assertion removed, assertion made vacuous, a writable bystander accepted, the declaration
  ignored by the allowlist - are all killed, as are the guard dropping the declaration, the
  census dropping the bystanders, `IdentityAccountsAmong` ignoring the allowlist, `Require` not
  throwing, and the ordering that would put the gate out of CI's reach. The two equivalents were
  reasoned out rather than pinned harder: reordering the bystander deny BELOW the identity-grant
  check changes no answer (both branches return false), and classifying a writable bystander as
  policed is unreachable while the allowlist denies every bystander and the loop skips the hub.
  Replacements that DO change behaviour were run for both and killed.

- [x] **DONE (2026-08-24) - the tripwire REFUSES a configuration it can prove nothing from, and
  the corpus stores are declared bystanders.** The maintainer's answer to the open question
  above was **refuse always**, on the reasoning that a guard which cannot fail is worse than no
  guard because it reads as coverage in every report it appears in.

  **Before.** `Refusal()` fired only on a self-contradicting declaration. A configuration with no
  watched non-hub store denied every write - one PST that is also the hub, or a hub plus stores
  the identity-draft grant still opens up - printed `NO STORE THIS CENSUS WATCHES CAN PRODUCE A
  FAILURE` and proceeded. **Now** `TripwireWatchReport.Refusal()` covers both, `Usable`
  (`Sound && !ProvesNothing`) is exactly its negation, and both reasons come back in ONE message
  so a machine with both faults does not need two live runs to find out. `EnsureBaseline` was
  unchanged: it already refuses on whatever `Require` throws, ahead of the health gate and every
  COM call, which is what keeps the gate reachable from CI.

  The refusal is written for whoever hits it, who is configuring a machine and has not read the
  source: it names the hub and says why it is exempt, lists the watched stores the suite may
  still write to, and gives the fix in the two settings keys - one line when the machine already
  has a second store, three steps when it needs one. It also says outright that nothing turns it
  off.

  **No opt-out, deliberately.** A flag by which a single-store machine declared "I accept a
  census that cannot fail" would be exactly as much typing, in exactly the same file, as the
  declaration that actually fixes the configuration - and it would leave the tripwire off. An
  empty PST plus two settings keys lifts the refusal and gives a real guard; there is no machine
  for which the flag is the better answer. If one is ever wanted, `TripwireVacuousCensusTests`
  pins the "nothing turns this off" sentence, so it cannot be added by accident.

  **`Corpus A` is now declared a bystander in `Testbed/live-test-settings.example.json`.** No live
  test writes to a corpus - `LiveCorpusFreshness` reads the manifest and never the store, and
  re-anchoring is an operator action from the accountless profile - but the store must be in
  `expectedStoreDisplayNames` to be censused, and that put it inside the identity-draft grant.
  Two code paths wrote into it as a result: the identity tests (one draft per granted store) and
  the post-run artifact sweep, which counts `[OutlookAI-McpTest]` subjects and deletes what it
  finds - a tag `CorpusPlan.BuildSubject` puts at the front of **every** corpus subject. Both are
  refusals at the write guard now. `Corpus B` is deliberately NOT declared there: it lives in the
  other Windows account's profile, and a declared bystander the profile does not mount is
  censused, not found, and refuses the tier. It belongs in that machine's settings file.

  Pinned by 25 new T1 tests (`T1\TripwireVacuousCensusTests`, `T1\BystanderCorpusDeclarationTests`
  - the second parses the committed example through the real loader, which nothing did before).
  2370 -> 2395 `Category!=Live`, 0 failures. One pre-existing test changed:
  `TripwireBystanderStoreTests.OnePstThatIsAlsoTheHub...` asserted the warning and now asserts the
  refusal. **No live run.** `Docs/live-tier-on-the-vm.md` needs the matching edits (§1.3, §6, §7);
  they are the maintainer's.

- [x] **DONE (2026-08-25) - the identity tests say PROVED NOTHING instead of passing on a machine
  with no account to verify.** Option (1) of the four below, which was the recommendation.

  **The defect.** `LivePhase4Fixture.IdentityAccounts` was
  `IdentityAccountsAmong(expectedStoreDisplayNames)`. On the documented layout - hub, `Corpus A`,
  `OutlookAI Bystander`, the last two declared bystanders - that list is EMPTY, and its two
  consumers are `foreach` loops whose whole body is the test, so
  `LiveDraftTests.IdentityDrafts_BusinessAccounts_RightStore_NeverDisplayed_DeletedImmediately`
  and `LiveDraftOptionsTests.NewDraft_BusinessAccounts_BodyAboveTheirOwnIntactHtmlSignature`
  iterated nothing, asserted nothing and reported green. Confirmed rather than assumed: xunit
  2.9.3 with no assertion-counting hook passes a `[Fact]` that asserts nothing, so the empty case
  really was a green pass and not a skip.

  **Now.** `T2/LivePhase4Fixture.cs` carries a pure `IdentityDraftCoverage` /
  `IdentityDraftCoverageReport` pair, and `IdentityAccounts` is a METHOD taking a sink and a name
  for what would not run. Every run prints a coverage line - `identity coverage: N of M non-hub
  store(s) the write allowlist grants an identity draft in` - so a passing identity test says how
  many accounts it visited rather than leaving it inferred from the test's name. When N is 0 it
  calls `Settings.RequireProductionPopulation`, which **throws on Production** (an empty list
  there means the settings have drifted) and no-ops on Portable, and then prints the
  `PROVED NOTHING:` line naming each withheld store and its reason. Same idiom as
  `LiveManageSignatureTests` and `LiveStaleIndexRowTests`; no new concept.

  **Partial coverage is announced, not refused** (judgement call, decided here): a machine
  granting two of three IS exercising the identity path, so calling that "proved nothing" would
  be false, and on a Production profile it would refuse a run over a declaration somebody made on
  purpose. It gets ` - PARTIAL: this test exercises the granted ones only` on the coverage line.

  Pinned by 11 new T1 tests (`T1/IdentityDraftCoverageTests`), which read the COMMITTED example
  settings through the real loader for the VM-layout claim, exercise both profiles, both
  withholding reasons, the partial case and the hub-only case - and read the two live call sites
  out of their sources, because that is the one thing a pure function cannot pin. 2395 -> 2406
  `Category!=Live`, 0 failures. **No live run.**

  Option (2) below - **a `Requires` trait naming "two mail accounts"** - is still open and is the
  maintainer's: the capability vocabulary in `LiveTierInventoryTests.AllCapabilities` is pinned
  against `Docs/live-tier-on-the-vm.md` by `check-pinned-constants.ps1`, so adding a value means
  editing that runbook in the same commit. It would stop the VM SELECTING these two tests at all,
  which is better than selecting them and printing PROVED NOTHING - but it is a documentation
  edit this task was not allowed to make.

  1. **`Settings.RequireProductionPopulation("a business account to verify identity in")` plus a
     `PROVED NOTHING:` line and return**, the idiom `LiveManageSignatureTests` and
     `LiveStaleIndexRowTests` already use. Throws on Production, says so on Portable. Two lines
     per test, no new concepts.
  2. **A `Requires` trait these two tests do not have** - the real requirement is "two mail
     accounts", not `MailAccount` + `MultipleStores`. Correct, and it means the VM never selects
     them rather than selecting and skipping them.
  3. **Assert the list is non-empty** and let them fail on a machine that cannot run them. Most
     honest, worst behaved: it fails the VM's suite for a machine property, not a defect.
  4. **Leave it, and rely on the runbook** saying a green identity test on this machine means
     nothing. Cheapest, and exactly the kind of documentation-only fix that has failed here
     before.

- [x] **DONE 2026-09-15 - the two that could pass proving nothing now say so; the third is left
  alone with its reason. A FOURTH was found and fixed with them.**

  **What shipped.** `T2/LivePopulationCoverage` - pure, generic, no COM and no settings file - is
  the one place that decides what a run says about an empty population. It prints a `coverage:`
  line on EVERY run (not only the empty ones, so a passing test says how much it visited rather
  than leaving it inferred from the test's name), calls `Settings.RequireProductionPopulation`
  when the population is empty - which **throws on Production**, where an empty population means
  drift, and no-ops on Portable - and then prints a `PROVED NOTHING:` line naming the population,
  what did not run, what a green result there does and does not mean, and the remedy. Same idiom
  as `IdentityDraftCoverage`, `LiveManageSignatureTests` and `LiveStaleIndexRowTests`; no new
  concept. The remedy sentence is REQUIRED rather than optional: a PROVED NOTHING line that does
  not say what to do about it is a line people learn to skip.

  Fixed at three call sites, pinned by 16 new T1 tests (`T1/LivePopulationCoverageTests`), which
  also read the call sites out of the sources - the one thing a pure function cannot pin. 2443 ->
  2491 `Category!=Live` with the census and sweep work below, 0 failures. **No live run.**

  1. **`T2/LiveFolderScopeTests.DelegateFirstLevelFolders_StillResolve_AndTheWholeMailboxIsUnfiltered`**
     - fixed. Both delegate tests now obtain the list through one private `DelegateStores(...)`, so
     the two can no longer answer the same question differently. **Its sibling keeps its
     `Assert.True(delegates.Count > 0)` deliberately**: the defect being fixed is a test that
     passes proving nothing, and that one never did - weakening it to an announcement was not part
     of the job and would be a decision, not a fix.
  2. **`T2/LiveSignatureTests` line 60** - fixed. The `Assert.All` now runs over the guarded list,
     so an empty account list refuses on Production and announces on Portable instead of
     satisfying the assertion with no element examined.
  3. **`T2/LiveAttachmentKindRecallTests` line 291/301 - deliberately NOT converted.** Those two
     early returns print `SKIP (the parent-open assertion ONLY, ...)` and that is ACCURATE: the
     test asserts recall above them and only one assertion is skipped. Calling that "proved
     nothing" would be false, and a `PROVED NOTHING:` line that overstates is worth less than a
     `SKIP:` line that does not. If the distinction is ever wanted greppable, the answer is a
     third marker, not a reuse of this one - that is a decision and it is recorded as one.
  4. **`T2/LiveIndexSearchTests.FilterShapes_ReadAndAttachmentFlags_WorkUnder2s`** - a FOURTH,
     found in `Docs/vm-coverage-analysis.md` section 8 item 4 while correcting that file and not
     in the 2026-08-25 `foreach` sweep, because it is an `Assert.All` rather than a loop. Its only
     assertion about the has-attachments FILTER (as opposed to how long it took) went unexecuted on
     any store with no attachment-bearing indexed mail. Fixed the same way.

  <details><summary>Original entry</summary>

  Found 2026-08-25 while fixing the identity pair above, by reading every `foreach` in the live
  tier. Listed, not fixed - the scope is the maintainer's, and two of the three are one line each.

  1. **`T2/LiveFolderScopeTests.DelegateFirstLevelFolders_StillResolve_AndTheWholeMailboxIsUnfiltered`**
     iterates `expectedDelegateStoreDisplayNames` with no non-empty guard. Its SIBLING two methods
     up (`DelegateSubfolders_AreReachableAgain_...`) opens with
     `Assert.True(delegates.Count > 0, ...)`, so the omission is visibly an oversight rather than a
     decision. That list is `[]` on every Portable machine, including the VM. `Requires=DelegateStore`
     should keep it unselected there, but selection is a filter string somebody types, not a
     guarantee - which is the same reasoning that made the identity pair worth fixing.
  2. **`T2/LiveSignatureTests` line 60** - `Assert.All(outcome.Accounts, ...)` inside an
     `if (outcome.Accounts != null)`. An empty account list satisfies `Assert.All` vacuously, and
     the comment already says the test "stays tolerant". Weakest of the three: the surrounding
     test asserts plenty else, so it is a weak assertion rather than a vacuous test.
  3. **`T2/LiveAttachmentKindRecallTests` line 291/301** - two `SKIP (the parent-open assertion
     ONLY, ...)` early returns that print `SKIP:` rather than `PROVED NOTHING:`. These predate the
     idiom and are honest about what they skip; worth converting only if the distinction between
     "this assertion did not run" and "this test proved nothing" is to be greppable.

  Checked and NOT a problem, for the record: `LiveSendTests` and `LiveDraftTests`'
  `ArtifactSweep_AllThreeAccounts_ZeroTaggedRemain`, `LiveMailServiceTests.ListAccounts_*`,
  `LiveMoveArchiveTests.ArchiveResolution_*`, `LiveTableSortProbeTests` and
  `LiveDecodeVerifyTests` all either iterate `expectedStoreDisplayNames` (which the loader
  refuses to leave empty) or assert a count before the loop.

  </details>

- [x] **DONE (2026-08-25) - the measurement corpus has its OWN subject tag, so an artifact sweep
  cannot match it by construction.** The maintainer chose option (3) below. Found 2026-08-24 by
  reading, not by running.

  **The defect.** `LiveDraftTests.ArtifactSweep_AllThreeAccounts_ZeroTaggedRemain` and
  `LiveSendTests.ArtifactSweep_AllThreeAccounts_ZeroTaggedRemain` iterate EVERY
  `expectedStoreDisplayNames` entry, count subjects containing `OutlookAI-McpTest`, and call
  `DeleteTaggedArtifactsUntilStableZero` on anything above zero. `CorpusPlan.BuildSubject` put
  `[OutlookAI-McpTest]` at the front of every corpus subject, and the sweep's folder set (Drafts,
  Inbox, Sent, Outbox, Deleted, sync issues) covers four of the corpus's five populated folders.
  On the documented layout that is ~21,000 items in `Corpus A`, and before the bystander
  declaration the allowlist granted `Delete` on it. Declaring the corpus store fixed the deletion
  and left the sweep FAILING on that store instead, which is safe but wrong: a store deliberately
  full of tagged items can never satisfy "zero tagged artifacts", and a run whose normal outcome
  is a refusal gets muted.

  **What shipped.** `CorpusPlan.SubjectTag` is now `[OutlookAI-Corpus]`, a literal of its own
  rather than `RemediationRules.SubjectTag`. Corpus subjects read
  `[OutlookAI-Corpus][OutlookAI-Corpus:<id>#<ordinal>] ...` and contain the text
  `OutlookAI-McpTest` nowhere, so the sweep's DASL prefilter and its `Contains` cannot match one
  whatever any settings file says.

  The separation is held by `T1/CorpusTagSeparationTests` (17 tests), and it is held on the
  bracket-free FRAGMENTS as well as the bracketed tags - the sweep matches
  `%OutlookAI-McpTest%`, so a comparison of the bracketed tags alone would have passed for a
  corpus tag of `[X-OutlookAI-McpTest-Corpus]`. It also pins every place the tag is load-bearing:
  `MayDelete`, `MayRewrite`, the census/`corpus-reindex` scan, and the placement/date probe
  subjects, all of which route through `CorpusPlan.TryParseOrdinal`.

  **The objections to (3) were both answerable.** *Legality:* a corpus item is still deleted by
  the two independent keys mailbox-safety rule 2 requires - EntryID allowlist AND ordinal tag
  match; only which tag is matched changed. *Existing manifests:* an old corpus is now
  RECOGNISED rather than silently unmatched. `CorpusPlan.LegacySubjectTag` is a frozen historical
  literal, `ClassifySubject` returns `Legacy` for it, `TryParseOrdinal` still says no, and the
  scan counts them. `corpus-census` names the population and fails; `corpus-teardown` refuses
  BEFORE deleting anything, in one sentence rather than 20,000 per-item rule refusals;
  `corpus-reindex` refuses to write a manifest that teardown would not accept. Refusing rather
  than handling is deliberate: a corpus lives in its own local `.pst`, so deleting that file
  removes it completely - cheaper and more certain than a second delete predicate keyed on the
  artifact tag, which is the coupling this change exists to remove.

  Options as they stood, for the record: (1) sweep only stores the allowlist permits `Delete` on;
  (2) sweep every store but require the corpus tag to be absent from the match; (3) give the
  corpus its own tag; (4) leave it. **(3) chosen.**

- [ ] **Two follow-ups the tag split leaves for the maintainer.** Neither is a defect; both are
  wording the maintainer owns.

  1. **DONE - `CLAUDE.md` mailbox-safety rule 2 now names both tags.** ~~It said "every
     test-created item carries the `[OutlookAI-McpTest]` subject tag", which is false for corpus
     items.~~ **Verified 2026-09-15:** the project `CLAUDE.md` carries the suggested wording almost
     verbatim - "every test-created item carries a subject tag matched **ordinally** —
     `[OutlookAI-McpTest]` for live-tier artifacts, `[OutlookAI-Corpus]` for measurement-corpus
     items. **The two are deliberately different strings so that an artifact sweep can never select
     a corpus item**, and `T1/CorpusTagSeparationTests` enforces that they stay different (not
     merely unequal — neither may contain the other)." The parenthesis is stronger than what was
     suggested here and matches what the tests actually assert. Nothing is left to do.

     *(Original text, for the record: the falsehood was the dangerous direction - an agent reading
     it would conclude a corpus item is either sweepable or not test-created. The rule itself
     needed no change; deletion selection is still "EntryID allowlist AND ordinal tag match, both
     required", which corpus teardown obeys exactly.)*
  2. **ANSWERED - no, it must not SKIP them; it counts them and fails on a non-zero count.** The
     maintainer chose (c) over the recommended skip, and the recommendation was wrong for the
     reason recorded in the next item: a skip gives up the one thing worth knowing. See below.

- [x] **DONE (decision 54) - the sweep deletes only where the allowlist permits, counts
  everywhere the count tripwire watches, and FAILS on a count it may not act on.** Shipped in two
  passes; the maintainer chose option (c) - count, do not delete, refuse loudly - over the (a)
  skip this item originally recommended.

  **Pass 1 (2026-08-25, `T2/ArtifactSweepPlan.cs`).** The walk moved out of the two live tests
  into a pure `ArtifactSweepPolicy`/`ArtifactSweepPlan`: one step per store, each carrying whether
  the allowlist grants `Delete` there. A `Sweep` store is purged once and re-counted (the
  documented sent-copy lag); a `CountOnly` store is counted and left alone, says so in its own
  per-store line, and a non-zero count there throws naming the store, the count and why nothing
  else would have caught it. `T1/ArtifactSweepPlanTests` pins it, including that the purge
  delegate is never handed a store the allowlist refuses.

  **Pass 2 (2026-09-15).** The walk was still over `expectedStoreDisplayNames`, which is NOT the
  watched set: `LiveStoreCountTripwire.WatchedStores` is that list UNION
  `expectedDelegateStoreDisplayNames` UNION `bystanderStoreDisplayNames`. So every delegate/shared
  mailbox was censused for LOSS and never counted for ARRIVAL, and a bystander declared only among
  the delegates - which `BystanderCorpusDeclarationTests` explicitly permits - was not visited at
  all. `Assess(LiveTestSettings)` now plans over `WatchedStores` itself, so the two guards cover
  one set rather than two overlapping ones, and a withheld store says WHICH kind of off-limits it
  is: declared bystander, declared delegate/shared (rule 3), or simply ungranted. Three new pins,
  including `TheSweepVisitsEveryStoreTheCountTripwireWatches`, which is set equality rather than a
  spot check.

  **Why not the skip this item recommended.** The usual fallback argument does not hold: the count
  tripwire fires on a per-store item-count DECREASE, and an artifact appearing in a bystander is an
  INCREASE. A skip would have been the only guard either way, and it would have reported nothing.
  Rule 4 also makes the zero-artifact proof mandatory over every watched store, which a skip
  narrows and a count does not.

- [x] **DECIDED 2026-08-25 - re-anchoring is no longer the maintenance path. Rebuild instead.**

  **Rebuilding is the supported way to deal with a stale corpus:** `corpus-teardown --execute`
  (or delete the `.pst`), then `corpus-build`. It is deterministic, and the recorded build was
  20,000 items in 13m25s.

  **`corpus-reanchor` is not to be used until its write path is diagnosed.** Its date writes do
  not land on already-delivered items: the write method is chosen by a probe that creates
  THROWAWAY items - the dry run says so outright, "the date probe was not run (it creates
  items)" - and is then reused, unverified, on existing ones. A run over 20,000 items on
  2026-08-24 reported `rewritten 20,000, refused 0, failed 0` while dating every item inside the
  six minutes the tool had been running: the whole age-band structure the corpus exists for
  replaced by "everything arrived while the tool ran", and the manifest overwritten with the
  read-back values as though they had been the intention.

  **The command is KEPT, not deleted.** The per-item `CorpusReanchor.WriteLanded` check added
  afterwards now refuses on the FIRST item, and that refusal is the evidence: it is what stopped
  a re-anchor destroying a corpus a second time, and deleting the command would delete the
  record of it.

  It now refuses when invoked and prints all of the above - in the TOOL, not only in the docs
  (`CorpusCommands.ReanchorRetiredNotice`, printed before every argument check so it is reachable
  from CI and so an operator with a typo is still told the command is retired). Pinned by
  `T1/CorpusTagSeparationTests.Reanchor*`. `--diagnose-write-path` is the one way past it,
  deliberately named after the only remaining purpose rather than `--force`, and it prints the
  notice too. Also recorded in `Program.cs`'s usage, `Testbed/README.md` §3, and the console's
  `--help` output.

  **Still the maintainer's:** `Docs/corpus-measurement-plan.md` line 116 still calls
  `corpus-reanchor --to now --execute` "the repair", and the paragraph under it rejects
  regenerating on the grounds that "the numbers above are held against THIS snapshot, and a
  regenerated corpus is a different population wearing the same figures". That objection is real
  and this decision overrides it - a rebuild from the same seed, anchor and count IS the same
  population, since the plan is a pure function of (seed, ordinal, field) with no clock in it;
  only the anchor moves. `Docs/live-tier-on-the-vm.md` needs the matching edit. Neither file was
  touched here.

- [ ] **PARTLY FIXED 2026-09-15 - option (2) shipped; option (1) is the COM half and still needs a
  live run.** Fix the census's identity-to-count degradation, which is why the tripwire needs a
  re-census at all on a stable mailbox. Found by reading during the 2026-08-24 investigation.

  **What shipped (option 2, "carry the reason").** `FolderCensus.CountOnly` now REQUIRES a
  `CensusCountReason`, and refuses `Walked` - so a count-only reading whose reason says it was
  walked cannot be constructed, and "reason not recorded" cannot quietly become the commonest
  answer. `CensusIdentityPlan.TryIdentify` reports which of the six refusals applied, the walk
  failure path reports `TableUnusable`, and `T2/CensusReadingStrength` - pure - turns a PAIR of
  readings into the clause the verdict carries. Three things follow:
  - **The wrong sentence is gone.** `EvaluateByCount` said `(folder above the identity budget)`
    whatever the cause. That was right in one case of six and pointed the reader at the wrong
    number in the other five - in an emergency, in a message read once, by somebody who believes
    mail has just been deleted.
  - **A degraded pair says it is degraded.** An `ITEMS LOST` over a folder the baseline identified
    and this pass could only count now says the POST-RUN reading was WEAKER, names why, and says
    the same mailbox state can read as a loss on one pass and as filed on another for that reason
    alone - so "this folder lost items" and "this reading was weaker than the one it is compared
    against" stop printing identically.
  - **The silent case is noted.** A degraded pair whose count did NOT move is where the guard
    quietly loses its teeth: the baseline could tell a filing from a deletion there and this pass
    cannot, so an item removed while another arrived is invisible. Noted, never failed - nothing
    was observed to leave.

  Pinned by 22 new T1 tests (`T1/CensusReadingStrengthTests`), including a source read of the live
  census's call site, which is the half no CI test can execute. **Nothing about which runs FAIL
  changed**: the same deltas fail, with a verdict that now says what it is made of.

  **Still open: option (1), re-walk the degraded folder before concluding anything.** That is the
  only one that removes the false failure at its SOURCE rather than explaining it, and it is one
  COM table read inside `CaptureFolder` - so it cannot land without a live run to check it.
  Option (3), refusing to compare a degraded pair at all, stays rejected: noisier by a lot, and it
  would fail runs for a property of the census rather than of the mailbox.

  <details><summary>Original entry</summary>


  **The defect.** Whether a folder is compared BY IDENTITY or BY COUNT is decided independently
  on each pass, and the post-run decision is timing-dependent. `CensusIdentityPlan.Repeating`
  refuses a folder that grew past `500 x 4`; `ShouldIdentify` refuses one once the 120 s
  identity budget has expired for that store; and `WalkFolderItems` returns null - meaning
  "count this folder" - on any COM call failure, a missing column, a row with no EntryID, a
  duplicate EntryID, `EndOfTable` false, or a count that moved under the read. Any of those on
  the post-run pass but not the baseline silently switches the folder from
  `EvaluateByIdentity` to `EvaluateByCount`.

  **Why that matters.** The count rule cannot exonerate a filing and cannot see a departure
  masked by an arrival. So the SAME mailbox state yields `note: filed (not loss)` on one reading
  and `ITEMS LOST` on the next, purely because the second reading was weaker. That is a census
  that reports differently twice with nothing having changed - the thing the original "treating
  as enumeration noise" message blamed on COM - and it is exactly the shape a re-census 30 s
  later would clear, which is how it has been hiding.

  **It also lies about itself.** `EvaluateByCount`'s failure text says
  `(folder above the identity budget)`, which is one of at least five possible reasons and is
  the wrong one whenever the cause was the clock, a transient COM failure or an unusable table.

  Three ways to fix it, cheapest first:

  1. **Re-walk the folder, not the run.** When a folder the baseline identified degrades on the
     post-run pass, walk that one folder again immediately - one table read - before concluding
     anything. Removes the timing dependence at its source and is the only option that makes the
     re-census rung unnecessary for this class.
  2. **Carry the reason.** `FolderCensus.CountOnly(count, reason)`, and a failure that names it:
     "the post-run reading of this folder was WEAKER than the baseline's (identity time budget
     expired)". Does not fix the false failure, but makes it self-explaining and removes the
     wrong sentence.
  3. **Refuse to compare a degraded pair at all** - treat baseline-identified plus
     post-run-counted as an unmeasured folder and fail the run for that reason instead. Strictly
     honest, and noisier than (1) by a lot.

  (1) and (2) compose and are the recommendation. Nothing here was implemented: it changes what
  the guard proves, which is the maintainer's call.

  </details>

- [ ] **Two things `Docs/live-tier-on-the-vm.md` should say, found while answering "can the
  tripwire be always correct?" (2026-08-24).** Not edited here - another agent owns that file.
  - **AutoArchive must be OFF in the VM's Outlook profile**, and it belongs in section 2 beside
    the other profile settings. It is a client-side actor that moves items out of a PST on a
    schedule, which is indistinguishable from mail loss to a before/after census, and it is the
    one such actor a test machine can have.
  - **Section 7's prediction is now wrong in one respect:** on a `Portable` profile the retry
    ladder does not run at all (`TripwireRetryPolicy.None`), so a suspected loss on the VM fails
    on the first reading with `NO RE-CENSUS IS CONFIGURED` rather than after two re-censuses and
    a re-run. Open item 18 ("the re-census-then-re-run policy is decided and not built") is now
    closed in both halves.

  **Four more, from the bystander work (2026-08-24).** Same reason - not edited here.
  - **Section 1.3 and section 2.6 must say the bystander is DECLARED, not merely listed.**
    "The bystander is listed in `expectedStoreDisplayNames` and is never the hub" is now half
    the instruction: it also has to be named in the new `bystanderStoreDisplayNames`, and it
    must stay in `expectedStoreDisplayNames` (that is what censuses it and what
    `list_accounts` exactness counts). Listing it in only one of the two is a refusal, not a
    warning.
    **CORRECTED AND DONE 2026-09-24 (Q77): that last sentence was wrong.** The census adds every
    declared bystander back in, so one left out of `expectedStoreDisplayNames` is still watched and
    is not refused, and a store only in `expectedStoreDisplayNames` is the identity account's
    legitimate shape; the tier refuses only when no watched store is both non-hub and write-denied.
    The maintainer chose to correct the documents rather than the loader, and sections 1.3, 2.6 and
    2.10 now say what the code does. The 2.10 example and field table below are done too - with the
    split into a watched and an indexed list (Q70) on top.
  - **The section 2.10 settings example needs the new key**, matching
    `Testbed/live-test-settings.example.json`: `"bystanderStoreDisplayNames": [ "OutlookAI
    Bystander" ]`. Without it a rebuilder follows the runbook and gets a bystander the suite
    may still write to, which is the defect this closed.
  - **Section 6's "what to read in the output" gains a line**, printed straight after the
    settings line: `[tripwire] watch soundness: N declared bystander(s), M store(s) this census
    can fail on, K watched store(s) the suite may still write to`. `M=0` is the machine-readable
    form of section 7's "the guard runs and proves nothing", and it says so in the same words.
  - **Open behaviour item 20 is closed** and should say how: not by narrowing the grant - two
    live tests use it - but by a declaration the allowlist honours and the tripwire verifies.

  **Four more, from the refuse-a-vacuous-census work (2026-08-24).** Same reason.
  - **Section 1.3 must say the bystander is MANDATORY, not advisable.** "The bystander is the one
    people leave out, and the tripwire is useless without it" now understates it: without one the
    tier refuses to start, and no setting turns that off. Same for the sentence in section 2.6.
  - **Section 7's "with one PST that is also the hub" prediction no longer describes a run.**
    That configuration never reaches a census - `EnsureBaseline` throws `NO STORE THIS CENSUS
    WATCHES CAN PRODUCE A FAILURE` before the health gate and before any COM call. The paragraph
    should say so, because as written it tells a rebuilder what to expect from a run that cannot
    happen.
  - **Section 6's `[tripwire] watch soundness:` line can no longer report `M=0`** on a run that
    got as far as printing anything, so the "M=0 means the guard proves nothing" reading belongs
    with the refusal instead.
  - **The section 2.10 settings example and field table need the corpus store in
    `bystanderStoreDisplayNames`**, matching `Testbed/live-test-settings.example.json` and
    `Testbed/README.md` §3b: `[ "OutlookAI Bystander", "Corpus A" ]`. The table's
    `expectedStoreDisplayNames` row should also say that a declared bystander the profile does
    not mount refuses the tier - which is why `Corpus B`, ~~in the other Windows account's
    profile~~ **on the other GUEST** (corrected 2026-09-15: the two-Windows-accounts layout was
    replaced by two guests, `OutlookAI-Indexed` with `Corpus A` and `OutlookAI-Unindexed` with
    `Corpus B` - `49e563e`), goes in that machine's settings file and not this one. The reasoning
    is unchanged and now easier to state: it is a different MACHINE, so it is a different settings
    file.

- [x] **DONE (2026-08-24) - The tripwire's response to a suspected loss is bounded, and the
  census identity walk has a clock of its own.** Two maintainer decisions, both about the
  live tier's mailbox-safety machinery.

  **1. The retry ladder (`T2\TripwireRetryLadder`).** A suspected loss used to get exactly one
  confirmation census, whose only report was a single console line - and if the second census
  did not reproduce it, the run passed with nothing in the output to say a suspected loss had
  ever been seen. Now:

  - **at most 2 re-censuses, ~30 s apart**, each intersecting the survivors by failure KEY;
  - **stop the moment two censuses agree** - the second re-census is not taken if the first
    one cleared the delta;
  - **if it survives both, at most 1 re-run of the plausibly-implicated tests** (the guarded
    collections this run actually executed, which on a filtered run is a short list);
  - **if it still persists, fail loudly.**

  The two rungs answer different questions, which is why both exist: re-censusing asks "is
  this reading real?" (COM enumeration under a busy Outlook is not perfectly repeatable),
  re-running asks "did the suite do it?" (a person reading their own mail produces a one-off
  delta; a test that deletes reproduces it).

  **Every retry is a chance to convert a real loss into a pass**, so the loudness is part of
  the feature rather than decoration: the report names every attempt, what persisted, what
  cleared and what appeared for the first time; a delta that survives even one re-census is
  shouted whatever the final verdict; a pass that took retries carries the whole record and
  says so in the same summary line a clean run uses (`retry: 2 re-census(es), 1 re-run(s),
  verdict PASSED (survived a re-census)` vs `retry: none needed`); and spending a bound is an
  escalation with its own `BOUND REACHED` line, never a quiet give-up. Affordable because the
  census is now cheap: 16.9 s a pass, so two are ~34 s of work against a 27-minute tier run.

  **The re-run rung is deliberately not attempted in-process.** Starting a second xunit run
  from inside the first one's teardown would re-enter the fixtures that are disposing and
  write to a mailbox with nothing left to sweep it. The live source therefore returns
  `Inconclusive` - which FAILS - and prints the command to run by hand. An experiment nobody
  performed exonerates nothing, so this can only ever make the tier stricter. Wiring a real
  re-run driver (the VM harness, or a script) is a one-method change; the policy is already
  pinned for both outcomes. **SUPERSEDED 2026-08-24 by the entry above:** the driver is wired
  and spawns a SEPARATE PROCESS, which is what makes the rung safe; and a re-run that clears a
  delta now reports `PASSED WITH A SURVIVED DELTA` and still exits non-zero. The bounds are also
  no longer universal - they belong to the `Production` machine profile, and every other profile
  gets none.

  Pinned by 12 new T1 tests (`TripwireRetryLadderTests`) against a fake census source - no
  COM, no Outlook, no mailbox, no wall clock. The fake THROWS when the ladder asks for one
  more census than the case scripted, so a ladder that loses its bound fails fast and by name
  instead of hanging.

  **2. The census identity budget is 120 s (`CensusIdentityPlan.DefaultIdentityTimeBudgetMs`).**
  Question 2 below - "should the 3-minute STA timeout move?" - is answered, and the answer is
  that it was the wrong knob. The identity walk had no clock of its own at all: it shared the
  mailer's 3-minute STA join with the folder-tree walk and everything else, so nothing could
  stop a slow walk except the join killing the whole store's census and refusing the tier -
  exactly what happened on 2026-08-20. The walk now stops itself after 120 s and the folders
  it did not reach are COUNTED, the same degradation the per-store item budget and an unusable
  table already produce, printed as `IDENTITY TIME BUDGET EXPIRED (120 s) - N folder(s)
  counted instead of walked`. Every folder is still counted, so the count rule still guards
  the whole store, and a store that cannot be counted still refuses the tier.

  120 s is a **ceiling to be narrowed from VM measurements, not a target**: the only trial
  that exists is 16.9 s for the whole 5-store pass, one run is not a distribution, and the
  risk is asymmetric - too low kills a working operation, too high costs nothing when the work
  finishes early. The size budgets (500 per folder, 3,000 per store, 4x growth headroom) did
  NOT move; they decide what the guard proves, which is question 1 below and still open.

  **The rung above moved with it.** `LiveOutlookTestMailer.CensusStaBudget` is now the identity
  ceiling plus the ordinary 3-minute join (300 s), because a budget that can never expire -
  something above it fires first - is not a budget, and this repository has already shipped
  that failure once (the sweep's inner soft budget equal to its outer hard deadline,
  2026-08-18). `DefaultStaBudget` stays at 3 minutes for every other mailer operation: it is a
  hang detector for a wedged Outlook, not a work allowance. Pinned by 9 new T1 tests
  (`CensusIdentityBudgetTests`), the ordering and the derivation included.

- [x] **DONE (2026-08-20) - The count tripwire's census could not finish on a real Exchange
  profile, so the live tier refused to run at all.** The first run since the census began
  capturing identities ended before a single test executed:

  ```
  REFUSING to run the live tier: the baseline per-store census for 'shared-mailbox@business.invalid'
  could not be taken (TimeoutException: Test mailer STA operation timed out.).
  ```

  **The refusal itself is correct and is unchanged** - an unmeasured mailbox cannot be proven
  untouched, and fail-closed is the whole point of the guard. What was wrong is that the
  census was too expensive to complete.

  **The cost driver, established by counting the calls the census makes rather than by
  guessing.** Per store, per census pass, the old census cost roughly: 15 calls of setup,
  12 for the six `GetDefaultFolder` volatile probes, about 8 per folder for the tree walk
  (`Name`, `EntryID`, `DefaultItemType`, `Folders`, `Folders.Count`, the child fetch, `Items`,
  `Items.Count`) - and then **five cross-process calls for every item walked**: `Items[i]`,
  which OPENS the message, plus `EntryID`, `ReceivedTime`, `Size` and `Subject`. At the
  3,000-item per-store budget that last term alone is **15,000 round trips, about 94% of the
  whole census**, and everything else is two orders of magnitude smaller. It needs only 12 ms
  per call - or ~60 ms per item opened - to exceed the 3-minute STA budget, and a shared or
  delegate Exchange mailbox that is not cached locally is squarely in that range. The
  prediction of "well under a second" was made about two local PSTs, where it was right.

  **The fix: the walk is a bulk table read.** `Folder.GetTable` with `ReceivedTime` and `Size`
  added as columns (`EntryID` and `Subject` are already default columns), read
  `CensusTableRowBatch` = 200 rows at a time through `Table.GetArray`, which is one round trip
  per 200 items instead of five per item. The same 3,000 items now cost about **fifteen calls
  instead of 15,000**, and the folder tree walk becomes the dominant term. Nothing about the
  budget moved: it now bounds bytes and memory rather than round trips.

  **What it still proves - all of it.** Same counts (still `Items.Count`), same per-item
  EntryID identity, same move-stable fingerprint (received instant plus size, no subject and
  no body), same tag flag, same fail-closed refusal, same "a folder whose walk fails degrades
  to a count, never to nothing". Three cross-checks now have to agree before a walk is
  accepted: the table hands back exactly as many rows as the count promised, no EntryID
  repeats, and the count is unchanged afterwards.

  **What changed, precisely, and it is two things.**
  1. A folder whose table will not carry all four columns is recorded as a COUNT, where the
     old code would have produced identity without a fingerprint. That is deliberate:
     identity without a fingerprint cannot prove a filing, so it would turn a person filing
     mail during a run into a suite failure, and identity without a subject would say
     "undecidable" over a removal the suite itself caused. The number of folders that fell
     back is now printed, so this cannot happen quietly.
  2. The fingerprint's received instant comes from the table's date column, and an
     unspecified `DateTimeKind` is read as UTC (what Microsoft documents for the `Table`
     object, and the contract `DaslDateLiteral` already states for this solution). If that
     reading were wrong the tripwire's DECISIONS would not change - every value at both ends
     of a comparison comes through the same method - and only the instant printed beside a
     departed item would be offset by the machine's UTC offset.

  **A silent timeout is now a diagnosis.** Each store's census prints its own folder count,
  what identifying it cost and its elapsed ms, and a refusal names how far the census had got
  when it stopped (`CensusIdentityPlan` doubles as the progress record). The 2026-08-20
  failure could not distinguish a slow folder tree from a slow item walk; the next one will.

  Pinned by 16 new T1 tests (`CensusTableRowTests`, plus two in `CensusIdentityPlanTests`).
  The projection, the column map and the bulk-read shape check were deliberately written as
  PURE functions in `T2\CensusTableRow` so CI can reach them - the COM walk around them still
  cannot be executed by any non-live test.

  **Mutation-checked: 26 decision lines, 15 caught, 11 not** (table:
  `tmp-aitrace/mutation-table.md`). The split is clean and structural - every line a non-live
  test can reach was caught, and **all 11 that were not are inside `CaptureMailFolderCensus`,
  which no non-live test can execute a line of**. They are, with what each would need:
  `plan.NoteFolderMeasured()` and `plan.NoteDegradedToCount()` at their call sites; the negative
  and empty `expectedCount` guards; the `!columns.IsUsable` degradation; the per-batch
  `Math.Min` that asks only for the rows still owed; the `EndOfTable` check after the walk; the
  `ConfirmUnchanged` re-read; `AddCensusColumn` trying both spellings; and the two log lines in
  `LiveStoreCountTripwire.Capture`. Each needs the same thing: a seam that lets a fake stand in
  for `Folder`, `Items` and `Table`, which is the cheap substitute already proposed for the
  census generally elsewhere in this file. Until then they are covered by a live run and by
  nothing else.

  **STILL OPEN - three questions for the maintainer:**

  1. **Should the per-folder identity limit rise now that identity is nearly free?** At 500 a
     4,900-item Sent Items and a 100,000-item Archive are counted, not identified, so a
     deletion there is detected but unnamed, and a filing OUT of them cannot be proven. The
     old objection was cost and it has largely gone: 5,000 items is 25 `GetArray` calls.
     Raising it changes what the guard proves, so it is not being changed as a side effect of
     making the census affordable. Options: leave at 500; raise to ~5,000 per folder with the
     per-store budget raised to match; or raise only for non-delegate stores.
  2. ~~**Should the 3-minute STA timeout move?** It is already per store (one `RunSta` per
     store), so a "per store rather than per operation" change buys nothing. It was left
     alone: the fix removes the term that could plausibly exceed it, and raising a timeout
     without evidence moves a silent failure later.~~ **ANSWERED 2026-08-24: it was the wrong
     knob.** The join is a hang detector and stays at 3 minutes for every other operation; what
     was missing was a budget belonging to the identity walk itself, which is now 120 s, and
     the census's own join is that plus the ordinary 3 minutes so the budget can expire inside
     it. See the 2026-08-24 entry above.
  3. **`AnUnspecifiedKindIsReadAsUtc_SoTwoCensusesAgree` cannot fail on a UTC machine.** It
     catches the mutation here (nl-NL, UTC+2 in August) and would not catch it on a CI runner
     set to UTC, because the two readings coincide there. No way was found to pin it
     machine-independently; it is recorded rather than papered over.

- [x] **DONE (2026-08-18) - The store-count tripwire could not tell the user apart from the
  tests, and said so loudly.** The 26.8-minute run passed all 107 tests and then FAILED at
  teardown:

  ```
  STORE COUNT TRIPWIRE: the live tier changed mailboxes it may not touch.
    ITEMS LOST: store 'shared-mailbox@business.invalid' folder 'Inbox' 170 -> 163 (-7).
    ITEMS LOST: store 'Ann van Example' folder 'Ongewenste e-mail' 1 -> 0 (-1).
    ITEMS LOST: store 'Ann van Example' folder 'Postvak IN' 52 -> 50 (-2).
  ```

  **CONFIRMED: the maintainer deleted that mail himself.** The alarm was a false positive and
  no mail was lost by the suite.

  **What was actually wrong, and what could not be fixed.** A before/after reading of a
  mailbox CANNOT name the actor - Outlook records that an item is gone, never who removed it.
  So the guard was not made quieter, and a removal it cannot explain still fails the suite.
  What changed is that it now measures enough to be CHECKED, and enough to stop being blind
  in the direction nobody had looked at:

  - **The census records item identities, not just counts**, for every ordinary folder it can
    afford (`T2/CensusIdentityPlan`: 500 items per folder, 3,000 per store, the hub and the
    self-pruning folders skipped because a shrink there is not evidence of anything). The hub
    keeps its existing treatment - exempt, policed by the zero-artifact sweep instead.
  - **A firing now names WHICH items left**, by EntryID plus a metadata fingerprint (received
    instant and size), and says where each one ended up. `-7` was unfalsifiable; seven ids
    sitting in Deleted Items can be confirmed or refuted in seconds. **No subject and no body
    is ever stored or printed** (S3) - the subject is read in-process only to set a boolean.
  - **Mail that was FILED is no longer reported as lost.** An item that left one folder and
    turned up in another ordinary folder of the same store is still there, and the census can
    prove it. That is the one exoneration the evidence actually supports, and a count could
    never see it. Rule-filing on a busy machine was a false-alarm class of its own.
  - **The blind half is closed: a removal masked by an arrival now fires.** A count that
    starts and ends at 170 while an item is destroyed and another arrives was invisible.
    That was the half "nobody has looked at" and it is the one real strengthening here.
  - **Every failure carries an ATTRIBUTION line.** It says "THE SUITE" only when a departed
    item carried `[OutlookAI-McpTest]` in a mailbox the write allowlist forbids - the one
    thing the evidence supports outright - and otherwise says plainly that the actor is
    undecidable and shows its working.
  - **Junk mail (folder id 23) joined the self-pruning set.** Junk expires on a server policy
    nobody here controls; `Ongewenste e-mail` going 1 -> 0 during a run is expiry, not loss.
    That is one of the three lines above gone on its own.
  - Fail-closed is unchanged: no baseline still means the live tier REFUSES to run, and a
    folder whose walk fails degrades to a count rather than to nothing.

  Pinned by 18 new T1 tests (`StoreCountTripwireTests`, `CensusIdentityPlanTests`).

  **STILL OPEN - one decision for the maintainer, and one unknown that needs a live run:**

  1. **The 2026-08-18 reading would still fail today.** Deleting your own mail during a run
     and a runaway test deleting it produce the same census. The remaining options are all
     policy rather than measurement: leave it strict (today), add an explicit
     "the mailbox was in use" declaration to the live-test settings that downgrades
     non-attributable removals to a loud warning, or require an idle machine. None was
     implemented, because a switch that can silence this guard is the maintainer's call.
  2. ~~**What the identity census costs on this profile has never been measured.** The
     estimate is seconds, not minutes, because the budget bounds it at 3,000 items per store
     per census and the walk is late-bound COM.~~ **ANSWERED THE HARD WAY, 2026-08-20: that
     estimate was wrong and the census timed out, refusing the whole tier.** The reasoning
     held for a local PST and not for an Exchange mailbox, where five late-bound calls per
     item are five server round trips. See the 2026-08-20 entry above; the walk is a bulk
     table read now, and the budget stayed where it was.

- [ ] **PENDING TASK - process `C:/Source/SixFive7/BrowserAI/.work/truncation-prompt-for-sibling-project.md`.**
  *(Path corrected 2026-09-15: it was written with a Windows backslash before `truncation`, which this
  file stored as a literal TAB - so the path as printed named a file that cannot exist and the `t` was
  missing from the name. Forward slashes here so it cannot happen again. The file DOES still exist at
  the corrected path, checked 2026-09-15, so this item is genuinely outstanding rather than moot.)*
  The maintainer asked for this at 09:00 on 2026-08-18. It is expected to be the portable
  description-budget prompt written for another project; read it and act on what it asks for. Recorded
  here because auto-compaction was imminent when it was requested.

- [x] **DONE (`eee02f2`) - `TryCreateDerivedDraft`'s cross-store retry is unguarded.** It re-attempted
  draft creation across every store on `r == null` alone, while its sibling loop in `TryUpdateDraft`
  only retried on `error == "ItemNotFound"`. Tracing the token before changing it turned up the
  opposite bug in that sibling: `TryUpdateDraft` and `TryDiscardDraft` never SET `"ItemNotFound"`, so
  their cross-store retries were dead code and a draft in a non-default store answered with an opaque
  COM code - `BuildDraftRefusal` even carries a written-out `case "ItemNotFound"` that could never
  fire. All three draft paths now set the token at their `GetItemFromID` and nowhere else, which
  tightens the first and revives the other two, and the rule is single-sourced as pure
  `MailService.ShouldSearchOtherStores` / `KeepSearchingStores` because the two loops disagreed only
  because it was written twice. ~~**Still open, deliberately:** four other loops (`TryReadItem`,
  `TryDisplayItem`, `TrySaveAttachment`, `TryGetSendableDraftState`, `TryGetMailInfo`) still retry on
  `r == null` alone. Three are read-only; `TryDisplayItem` opens a window and `TrySaveAttachment`
  writes a file, and both are classified MUTATING. Their COM layers do not set the token either, so
  tightening them without that groundwork would break them exactly as `TryUpdateDraft` was broken.~~

  **CLOSED 2026-08-18 - the remaining five are done, groundwork first.** Their COM layers now set
  `ItemNotFound` at their own `GetItemFromID` and nowhere else, so the token exists before anything
  reads it: `TryReadItem`, `TrySaveAttachment`, `TryDisplayItem`, `TryGetMailInfo` and
  `TryGetSendableDraftState`. All ten by-EntryID operations in `OutlookComSession` now set it at the
  same place, and the word itself is a shared constant (`ComErrorTokens.ItemNotFound`, aliased by
  `MailService.ItemNotFoundToken`) rather than two literals a compiler cannot relate - which is how
  the original pair came apart. The five service-layer loops then went over to
  `ShouldSearchOtherStores` / `KeepSearchingStores`, so nine of nine now decide the same way.
  The inner catch in each COM method is deliberately the SAME filter that method already captured,
  so this renames a failure and never changes which failures escape. Pinned by
  `T1/CrossStoreRetryScopeTests.cs`, which drives all five through the real service against a
  counting stand-in session: a non-open failure must stop at the first store, an absent reason must
  stop too (fail closed), and a genuine not-found must still reach every store - the last of those
  being the half that breaks silently.

- [x] **DONE (`eee02f2`) - One door back to the cross-store attribution defect.**
  `MailService.ApplySweepCounters` fell back to whole-sweep totals when a store was named but
  `result.PerStore` was empty. Guarded rather than commented: `store != null` alone now decides, a
  missing entry answers zero, and zeroes make `DescribeCoverageGaps` raise `nothing_swept` with
  `degraded: true`. That is the loud, safe direction - "no coverage attributable to this store"
  instead of lending it another account's - and a future third construction site that forgets
  `PerStore` fails visibly instead of silently reopening `c515565`. Pinned in T1.

- [x] **DONE (`1460ddc`, audited 2026-08-18) - A useful error message never reaches the caller.**
  An `exhaustive` search naming a folder that does not exist came back as an opaque
  `ComHostRemoteException: "Exception has been thrown by the target of an invocation."`
  instead of the message the code takes trouble to write:
  `"Folder 'X' was not found in store 'Y' (...). Use list_folders for paths."`
  (`OutlookComSession.cs`, the exhaustive scan's folder resolution). Reproduced 2026-08-18 on
  a primary store and on a delegate store, before and after the DASL date fix, so it is
  independent of that work.

  It is a reflection-invocation wrapper swallowing the inner exception's message somewhere on
  the COM-host pipe, which means the diagnosis is "where does the wrapper lose it", not "write
  a better message" - the good message already exists. Worth checking whether OTHER deliberate,
  actionable errors from inside the COM host reach callers intact, because this one does not
  and nothing noticed until a probe happened to hit it. An agent that cannot tell "no such
  folder" from "something went wrong" retries blindly instead of calling `list_folders`.

  **Where it was lost:** two reflective hops in series - `GatewayRoutingProxy.Invoke`'s
  `targetMethod.Invoke` and `ComHostServer.Invoke`'s `method.Invoke` - wrapped the session's
  exception twice, and the server peeled exactly one layer, so the INNER wrapper is what went
  on the wire: type `TargetInvocationException`, that one sentence as its message, and null
  for both HResult and Reason. `1460ddc` fixed it in two independent places (the routing proxy
  unwraps its own hop with `ExceptionDispatchInfo`; the server's peel is now a loop), and this
  TODO entry was simply never marked.

  **The audit the entry asked for is now done**, over all 26 contract methods and both
  channels, in `T1/ComHostErrorFidelityTests.cs` - the whole child side runs for real over an
  in-process pipe, with the parent's own mapper rebuilding what comes back. Result: every
  operation delivers its own message intact; every one of the 14 exception types the mapper
  models arrives as itself; COM HRESULTs and refusal reasons survive; and the `out string?
  error` channel (which the exception path says nothing about) delivers its token for all 17
  operations that use one. Proved by reinstating the defect - with both unwraps removed, 19 of
  the 20 audit cases fail; the survivor is the token channel, which never crossed the
  exception path. **Two residual losses were found and fixed:** an unmodelled child-side type
  reached the agent labelled `ComHostRemoteException` (the name of the pipe, not of the
  failure) because `RemoteType` was carried on a property nothing read - the tool layer now
  reports it; and the mapper's own comment claimed that name went into the message, which it
  never did. Invariant 10 in `check-pinned-constants.ps1` now fails the build when the COM
  layer raises a type the mapper does not model.

- [ ] **Run the index-collation probe on the live profile** - `T2 LiveOrderKeyCollationTests`
  (read-only, index statements only, no COM and no mailbox writes). It answers two things the
  B3 follow-up could only reason about, both recorded in `QUESTIONS.md` under Q8 and in
  `Docs/magic-numbers.md` beside `WsSqlBuilder.OrderKeyFloorUtc`:
  - [ ] **Where the provider sorts a NULL under `ORDER BY System.Message.DateReceived DESC`.**
        If last, the displacement refetch never fires and the guard is free; if first, it fires
        on every truncated search and each one costs a second index statement. The guarantee
        holds either way - this decides only what it costs, and it is the number that belongs
        in the magic-numbers row, which currently says "not measured".
  - [ ] **Whether the provider accepts the `1601-01-01 00:00:00` floor literal** and treats the
        comparison as "has a value". If it does not, the refetch fails and searches that need it
        return a short answer flagged with `index.candidatesExhausted` - loud, but the guarantee
        then rests on a query that never runs.

  **PARTIAL ANSWER, measured 2026-08-18 on this machine, directly against `Search.CollatorDSO`
  (three read-only SELECTs, no Outlook, no mailbox).** Under `ORDER BY System.Message.DateReceived
  DESC` over a predicate matching the whole index, the first 25 rows were **all dated** - and on a
  developer machine files vastly outnumber mail, so had undated rows sorted FIRST the block would
  have been entirely undated. Under `ASC` the first 25 were the oldest mail rather than undated
  rows, so they are not sorting lowest either. **The `1601-01-01 00:00:00` floor literal was
  accepted and returned rows.** So the displacement refetch should essentially never fire, and the
  guard is free in practice. Two readings fit the data and it cannot separate them: the provider
  may exclude rows lacking the ORDER BY property from an ordered result, or place them last in both
  directions - both give the same answer here, but they are different facts. **This does NOT close
  the item:** the statements carried no `SCOPE='mapi...'`, so they ran over the general SystemIndex
  namespace rather than the one the product uses. Full write-up and the exact statements are in the
  session trace folder under Downloads (`tmp-aitrace/nullorder-finding.md`).

- [x] **DONE 2026-08-18 15:12 against `2d28957` - Re-run the ten store-scope probes on the unindexed-PST machine.** The A4 fix (a `store`
  scope resolved against the profile Outlook has rather than against the index) is pinned in T1
  against stand-in index clients whose store catalog is empty, and against one that omits a store
  the profile has - both fixtures the suite had never had, which is why the defect shipped. What
  T1 cannot exercise is the real chain that produced the empty catalog in the first place: a live
  `DiscoverStoreScopes` over a SystemIndex that holds nothing for the profile, and the COM store
  list underneath it. Re-run the same ten probes that found this (the Hyper-V VM: one PST, not
  indexed, `WSearch` running, Outlook connected) and confirm probe 14 now answers with
  `index.storeNotIndexed: true` plus `no_index_frontier`, probe 15 still refuses and names the
  real store, and probes 11/12/13/17/18/19 are unchanged. Read-only: `search`, `list_folders` and
  `list_accounts` only, no mailbox writes.

  **Result: verified.** Probe 14 answers `degraded:true` `freshness:"partial"`
  `coverageGaps:["no_index_frontier"]` `sweep.storesWithoutIndex:["Outlook Data File"]`
  `index.storeNotIndexed:true` `scope.shape:"store_not_indexed"`. Probe 15 still refuses, with the
  new message naming the real store: *"Store 'no-such-store-xyz' was not found in Outlook. Known
  stores: Outlook Data File."* Probes 10-13 and 17-19 byte-identical to the pre-fix run. **One
  criterion the machine cannot test:** "does not widen" is unobservable on a single-store profile,
  since a widened search and a correctly scoped one return the same set; T1 covers it with an index
  stand-in that answers with a foreign store's mail. Evidence, and the pass criteria written before
  the fix landed, are in the VM working folder under Downloads (`tmp-outlookai-vm`), with the
  before/after transcripts beside them.

- [ ] **Re-run the unindexed-store probes on a MIXED profile - the one shape no machine here has.**
  Group A and E of `Docs/completeness-gaps.md` are now all closed (A1-A5, E1). Everything about
  them has been verified on two profile shapes: the fully-indexed developer profile, and the
  Hyper-V VM whose only store is an unindexed PST. **The shape that carries A1's residue is
  neither of those** - one INDEXED mailbox plus one UNINDEXED data file, so that the profile-wide
  frontier probe succeeds while one store is still absent from the index catalog. That is the
  ordinary "Exchange account plus archive.pst" desktop, it is what T1
  `UnindexedStoreReportingTests` models with a stand-in index client, and no machine to hand can
  produce it live. What T1 cannot exercise is the real chain: a live `DiscoverStoreScopes` whose
  sample returns one store's prefixes and not the other's, and `StoreHasIndexRows` answering
  false against a real SystemIndex for a mounted PST.

  Mount a PST on a profile that already has an indexed account (or add an account to the VM), do
  not add it to Indexing Options, then confirm READ-ONLY, with `search` only:
  - a plain unscoped search names it in `sweep.storesWithoutIndex` with `no_index_frontier`
    (this already worked - it is the regression guard);
  - an unscoped search with `before` older than 7 days reports `sweep.notNeeded:true` **and**
    `indexFrontierMissing:true`, `freshness:"partial"`, `degraded:true` - it used to say
    `freshness:"live"` with nothing else;
  - an attachment-only search reports `freshness:"index-only"` **and** `no_index_frontier`;
  - `outlook_health` shows the PST as `index.perStore[].inLocalIndex:false` with a problem line,
    while the indexed account still reports a frontier.

  Also worth measuring on that profile: the cost of the one COM store-list read the three
  no-sweep paths now pay (5-minute cached, so expected to be a pipe round trip), and whether
  `StoreIndexProbeBudgetMs` (1.5 s) is ever the thing that cuts the probe short.

- [ ] **An answer too big to frame: refused (done), but not yet prevented (open).** Found by the
  boundary audit on 2026-08-18. **The refusal and the measurement landed 2026-08-18; the four
  responses below are still the maintainer's to choose between, and nothing here pre-empts them.**

  **Done - (a) the refusal.** `ComHostServer.ServeAsync` now catches the framing refusal around
  its write and answers with a `ComHostResponseTooLargeException` frame naming the operation, the
  size and the limit; the serve loop keeps serving, so one oversized answer costs one call instead
  of the session. `ComHostErrorMapper` rebuilds the type, and `OutlookTools.GuardAsync` returns it
  as `ResponseTooLarge` with advice to NARROW the request rather than retry it. The testing
  objection below is answered by the fourth option it did not list: `ComHostServer` takes its
  ceiling as a constructor parameter defaulting to `ComHostProtocol.MaxFrameBytes`, so T1 reaches
  the branch with a 64 KB answer against a 4 KB ceiling - real serve loop, real framing, real
  mapper, no 64 MB allocation. Measured 2026-08-18: the two refusal tests run in 73 ms and all six
  new tests in 99 ms, against a T1 tier of 1 m 55 s.

  **Done - the measurement.** `ComHostFrameMeter` keeps a per-process high-water mark of the
  largest payload seen (both directions: encode and read, because the big frames are built in the
  child whose counters die with it) plus a refusal count. `outlook_health` reports both beside the
  limit, as `comHost.largestFrameBytes`, `frameLimitBytes` and `framesRefusedTooLarge`, and a
  refusal also raises a `problems` line. Lifetime is one SERVER process and survives child
  restarts, deliberately: the child is restartable and the question is about the product. So the
  number that says whether 64 MB is right is now collectable from any running install - it was
  previously unmeasured, which is why the entry below argues from the caps instead.

  **Done - (c), chosen by the maintainer 2026-08-18: cap bodies at the COM layer, so a frame that
  cannot be sent cannot be built.** (b) and (d) were the alternatives and were NOT chosen -
  `MaxFrameBytes` is unchanged and the sweep result is still one frame. Two bounds, both in
  `OutlookComSession`, both applied in `SnapshotBrief` where the body is read:
  `SweepBodyCharsCap` (500 000 chars, = `MailService.BodyCharsCap`, the largest body window `read`
  will ever return in one call) per ITEM, and `SweepBodyBytesBudget` (32 MiB, = `MaxFrameBytes / 2`)
  across the whole sweep. The per-item cap alone provably cannot do the job: the item count is
  4 folders x `SweepPerFolderCap` x every store, and the store count is unbounded, so 800 items at
  500 000 chars is already ~400 MB of theoretical worst case on ONE store. What it does instead is
  keep the budget FAIR - one enormous mail cannot spend it all and blind the sweep to everything
  behind it. The budget is counted in encoded BYTES rather than characters because the pipe escapes
  every non-ASCII character to six bytes: a character budget would have to be sized for that case
  and would then bite at ~5.5 M characters, which an ordinary unindexed-PST sweep really reaches.

  **The cut is never silent, and it is not a display truncation.** These bodies are matched against
  (`FreshMerge.MatchesTerms`) and shown to nobody, so unlike `read`'s windowing - which pages and
  loses nothing - a cut here can make a search MISS a real match. `ComMailBrief.BodyTruncated`
  carries the fact per item; `sweep.itemsBodyCapped` and `sweep.itemsBodyCappedUnmatched` reach the
  payload; the `body_cap` coverage code is raised on the INTERSECTION alone (cut AND unmatched),
  since a cut body on an item that matched anyway cost nothing; `sweep.bodyBudgetExhausted` says
  which bound cut, because the remedies differ. The two facts CAN be told apart and are; what
  cannot be settled is whether the term really sat past the cut, since that needs the text the
  bound refused to carry, so the sentence says "may be" and never "is". T1 `SweepBodyCapTests`
  (18 tests) plus two wire round-trips in `ComHostProtocolTests`, mutation-checked with 13 separate
  reverts, each disabling one decision.

  **What remains reachable, stated rather than implied.** (i) The NON-body half of a frame is still
  unbounded in the store count: per-item EntryIDs, StoreIDs, subjects and folder names are ~1-2 KB
  each, so ~40 mounted stores each holding 200 items in all four arrival-path folders inside the
  window would build an oversized frame carrying no body text at all. Never observed; the typed
  refusal is the backstop. (ii) The byte budget is enforced against an OVER-estimate of the encoded
  size (`EncodedBodyByteCeiling`), so it errs toward cutting early, never toward a frame that will
  not send. (iii) The bound has only ever been exercised in T1 - see the live-profile item below.
  (iv) `read` is DELIBERATELY not capped at the COM layer: `TryReadItem` still returns the whole
  body, plus the whole `HTMLBody` when `include_html` is set, so one pathological mail could in
  principle build an oversized `read` frame. Capping it there would break the one contract that
  makes `read` lossless - `bodyTotalChars` is measured from the full body and `body_offset` pages
  the whole of it, so a COM-side cut would make the total a lie and the tail unreachable. The
  measured `read` payload is ~0.5 MB, 0.8% of the limit. The sweep was the case worth closing
  because its size is driven by MAIL VOLUME rather than by one mail, and because its bodies are
  never shown, so a cut there costs matching rather than reading.

  **The other two frames that carry mail were checked and need nothing.** `ExhaustiveScan` and the
  `thread` walk both snapshot briefs with `includeBody: false` - the exhaustive tier matches
  server-side through DASL and the thread walk needs no body at all - so the sweep is the only
  frame in this server that ever carried body text in bulk.

  **MEASURED 2026-08-18 on the real 5-store profile, with that high-water mark** (read-only:
  `outlook_health`, `list_accounts`, four searches; nothing created, moved or deleted). Largest
  frame **441,930 bytes - 432 KB, 0.66% of the limit, about 152x headroom**; zero refusals.
  **This corrects the derived worst case below:** "reachable by ordinary use" is too strong. The
  filter-only search, the one that should have swept hardest, **timed out** - `Outlook did not
  respond to 'SweepFoldersNewerThan' within 30000 ms` - the supervisor replaced the COM host, and
  the search degraded to `index-only` and still answered with 100 hits. So **the 30-second sweep
  budget bites long before the 200-items-per-folder cap does**, and the cap arithmetic is the wrong
  worst case for an Exchange store. **SUPERSEDED IN PART, 2026-08-19: the 30 s budget is now 180 s,
  and with the bound lifted the frame measurement changes completely.** On a purpose-built corpus
  (one unindexed PST, 20,000 items across the four arrival-path folders, the 200-per-folder cap
  engaged) a single store's sweep produced a frame high-water of **10,734,599 bytes - 10.2 MB over
  758 items, ~13.5 KB per item**, and five such stores extrapolates to **~54 MB against the 64 MB
  limit**. So the 432 KB measured on the real profile was bounded by the TIMEOUT, not by the item
  caps, and `SweepBodyBytesBudget` (32 MiB) is load-bearing rather than insurance: it bites before
  the frame limit does, which is exactly its design intent. The residual PST case below is no longer
  the one this machine cannot produce - it has now been produced, on the test VM, and the bounds
  held. The residual risk narrows, and stays real: a fast LOCAL store
  absent from the index, where the window falls back to seven days, holding a lot of recent large
  mail - the archive/PST shape, and the one case this machine cannot produce, because the only
  unindexed store to hand is the test VM's and it is empty. **Bearing on the options:** (b) was not
  urgent on this evidence, and (c) was the one that would close the residual case outright - which
  is why (c) is what the maintainer chose (see above). The residual PST case is still the one this
  machine cannot produce, so the new bounds have never been exercised against real mail.
  Incidentally, the timeout path was observed working on a real profile for the first time: no
  hang, host replaced, honest degraded answer naming the reason.

  **The limit is reachable by ordinary use - derived from the caps 2026-08-18, not measured.** One
  `SweepFoldersNewerThan` answer is a single frame and `MailService` calls it with
  `includeBodies: true`, so a frame carries 4 arrival-path folders x `SweepPerFolderCap` (200)
  items per store, times every store in the profile. **The bodies were not capped at the COM
  layer** - `SnapshotBrief` took `item.Body` whole, and `BodyCharsDefault`/`BodyCharsCap` are
  applied in `MailService`, on the FAR side of the frame: they bound what the agent sees, not what
  crosses the pipe. **(They are capped there now - `SweepBodyCharsCap` / `SweepBodyBytesBudget`,
  2026-08-18 - so the arithmetic below is the worst case as it WAS.)** That puts 64 MB at ~80 KB average body on a one-store profile, ~27 KB on three
  stores, ~16 KB on five. An 80 KB body is an ordinary long quoted thread. **And the path there is
  the unindexed-store case**: the sweep window is normally minutes wide, so 200-per-folder never
  fills, EXCEPT when a store is missing from the index and the window falls back to seven days. So
  the more degraded the index, the larger the frame - and before the refusal landed, the frame
  bursting killed the subsystem that was compensating for the degraded index. It now refuses that
  one call instead, which is why (c) and (d) are still worth choosing between: the sweep on a
  degraded profile is exactly the caller with nothing left to narrow. This is where options (c)
  and (d) come from. Write-up in the session trace folder under Downloads
  (`tmp-aitrace/frame-size-analysis.md`).

  **The defect, as found (kept for the record; the refusal half is fixed).**
  `ComHostProtocol.EncodeFrame` refuses a payload over `MaxFrameBytes` (64 MB) by throwing
  `ComHostProtocolException` - a deliberate, specific, actionable failure. But it was thrown from
  `ComHostServer.WriteAsync`, which `ServeAsync` guarded with `catch (IOException)` only. So the
  exception left the serve loop, `Program.Main` printed it to stderr and the child exited with 1.
  The caller learned "the COM host went away", which is the one fact that says nothing about what
  to do next; the sentence naming the size and the limit reached only the child's stderr. This is
  the same species as the wrapper defect above - a good message that does not survive the process
  boundary - and it is the only other instance the audit found.

  **How likely is it?** Low - `McpServer/Docs/com-host.md` calls 64 MB "far above any real payload" and a
  `read` returns ~0.5 MB. The candidates are `SweepFoldersNewerThan(includeBodies: true)` and
  `ExhaustiveScan` over a large window. That "low" is still a derivation rather than an
  observation; the high-water mark now accumulating in `outlook_health` is what will replace it,
  and until an install has been read it says nothing on its own.

- [ ] **Verify the sweep's new body bounds against a live profile - T1 owns every decision above the COM call and none of the COM half.**
  `SweepBodyCharsCap` / `SweepBodyBytesBudget` landed 2026-08-18 and are pinned by T1
  `SweepBodyCapTests` (18 tests, mutation-checked). What T1 owns is the pure cut, the byte ceiling
  against the real serializer, the frame-half invariant, the payload fields, the coverage code, the
  advice split and the body-cache guarantee. What it cannot produce is a real `item.Body` big enough
  to cut, so **no swept body has ever actually been truncated on this machine.**

  - **What to confirm read-only, and it needs the shape the whole frame-size item is about:** a
    LOCAL store (PST/archive) absent from the index, so the sweep window falls back to
    `EmptyIndexSweepWindow`, holding enough recent large mail to move real body volume. Then an
    ordinary `search` naming that store should report `comHost.largestFrameBytes` (in
    `outlook_health`) well under `frameLimitBytes` with `framesRefusedTooLarge: 0`, and - only if
    something really was cut - `sweep.itemsBodyCapped` with its advice sentence.
  - **The two numbers worth measuring while that store is mounted**, because both are predictions
    rather than observations: the largest frame such a sweep actually produces (to see how much of
    the 32 MiB budget real mail uses), and the per-item cost of the body pass, which is one linear
    scan of at most `SweepBodyCharsCap` characters per item on top of the COM `.Body` read that
    produced it. The scan is expected to be noise next to the read; nothing has timed it.
  - **Unverifiable without a mailbox that has one:** whether any real mail body exceeds 500 000
    characters at all. If none ever does, the per-item cap is pure insurance and only the budget
    can ever bite - which would be the good outcome and should be recorded as such.

- [ ] **Measure the sweep and scan budgets against a known corpus - the tooling exists, the corpus does not yet.**
  The store shape the item above asks for cannot be borrowed from anywhere: every store on the real
  profile is indexed, so `EmptyIndexSweepWindow` never engages, and the Hyper-V VM's PST is the only
  unindexed store to hand and it is empty. So the corpus is built rather than found.
  `McpServer/OutlookAI.RemediationTools` gained five commands for it - `corpus-plan`, `corpus-probe`,
  `corpus-build`, `corpus-teardown`, `corpus-reindex` - and `Docs/corpus-measurement-plan.md` is the
  plan for what to run against the result and what each number would settle. T1
  `CorpusGeneratorTests` pins the size distribution, the date spread, the seeding, the store
  refusals, the teardown rule, the manifest format and the date-fidelity verdicts; only the COM
  calls are outside that tier, and they carry no decisions.

  - **Built once, 2026-08-19, and the measurement still has not been taken.** 40 000 items into
    the VM's PST in 12m27s at 50.9 items/sec, zero failures; resumability and determinism both
    demonstrated (a re-run skipped the 2 000 items an earlier timing run had made). Three faults
    came out of it, all now guarded in code rather than written down as cautions:
    - **Items were queued for delivery.** 5 532 landed in the target store's **Outbox** - inert
      on that VM only because its profile has no mail account. The store guard could not catch
      it: "local .pst" and "an account's delivery store" are not mutually exclusive.
      `CorpusSafety.EvaluateProfile` now refuses unless `Session.Accounts` is EMPTY, with no
      override. Stricter than "no account delivers here" because the object model cannot express
      the narrower rule - `SendUsingAccount` is per item, so any account may send a message that
      lives anywhere.

      **The population is identified, 2026-08-24.** The plan for that shape marks **5,532 items
      unread**, exactly - `corpus-plan` prints it now. So the queued items are precisely the ones
      the plan wanted left unread, and the read state was the only thing the builder treated
      differently: it set `MailItem.UnRead` and then wrote `PR_MESSAGE_FLAGS` WHOLESALE, as
      `MSGFLAG_READ` for a read item and as **0** for an unread one. Both are gone. One
      read-modify-write now carries the read state, clears `MSGFLAG_SUBMIT` on every item -
      that is the bit meaning "queued for delivery" - clears `MSGFLAG_UNSENT` only when the
      placement rung calls for it, and preserves every bit it does not own. **The mechanism
      inside Outlook is still unproved and only a build can prove it**, so `corpus-census`
      reports Outbox strays split by the plan's intended read state: a small build either
      confirms the identity or kills it.
    - **Every item was filed as a draft**, so the sweep saw 6 of 40 000 in 234-367 ms.
      `Items.Add` + `Save` produces an UNSENT item and Outlook files those in Drafts whatever
      folder they were added to; the sweep covers Inbox/Sent/Deleted/Junk and not Drafts. The
      root cause was a design fault of mine: the MSGFLAG_UNSENT write lived as a rung of the
      DATE ladder, so `--allow-undated` silently disabled placement too. `CorpusPlacement` is now
      its own probed ladder, and a rung passes only when the item's `Parent` is the target folder
      AND that folder's `GetTable` returns it.
    - **`corpus-reindex` and the post-teardown count looked only at Inbox/Sent/Junk/Deleted**, so
      with all 40 000 items in Drafts the recovery path would have reported ZERO and teardown
      would have claimed a clean store. Drafts (16) and Outbox (4) are in the scan set now. Same
      lesson as the Outbox omission `ComMailbox.SweepFolderIds` already records.
    - **Nothing in the tool noticed any of the three.** A person looking at Outlook found them.
      `corpus-census` closes that: a read-only scan compared against the plan - right count,
      right folders, one copy each, nothing stranded in Drafts or the Outbox - run by every
      build on itself and settable as its exit code.

  - **The placement probe's folder-table check is fixed, 2026-08-24.** Against an empty Inbox the
    move rungs verified; with ~22,000 items present the same rungs reported the item correctly
    parented and ABSENT from the folder's table, so the build refused a placement that works.
    The refusal was right given what it observed and the observation was wrong: the filter asked
    for every corpus subject in the folder and the walk stopped at its 2,000-row cap. It now
    filters on the probe's own reserved ordinal (`CorpusPlan.DaslSubjectFragment`, bracket-free
    so a `[` can never open a DASL character class), so it selects roughly one row; and reaching
    the cap is reported as INCONCLUSIVE rather than as "not there", with a refusal that blames
    the measurement instead of the store. The date probe's exclusion half had the same defect
    and is fixed the same way.

  - **A corpus expires silently, and now it does not (2026-08-24).** Anchored on a fixed instant,
    it stops filling the narrow measurement windows within weeks, and every test asking about
    them keeps PASSING because selecting nothing is a valid answer about an empty window.
    `corpus-verify` is pure - no Outlook, no store - derives the shift already applied from the
    manifest and refuses when any window under test has emptied; the live tier runs it
    fail-closed at fixture time from a new `corpus` settings block. `corpus-reanchor --to now`
    was the repair: an ABSOLUTE target, so it is idempotent and resumable, never creating, moving
    or removing an item, guarded by EntryID allowlist AND subject tags AND the expected ordinal.
    The manifest header's anchor is deliberately not rewritten - it is half the corpus's
    identity - so the shift is derived from the item lines and the re-anchor appends a
    replacement line per item. **Superseded 2026-08-25: the repair is a REBUILD - see below.**

  - [ ] **Move `T2/CorpusFreshnessTests.cs` to T1.** It is pure - no Outlook, no COM, no settings
    file, no `Category=Live` - and belongs beside `CorpusGeneratorTests`. It sits in T2 only
    because T1 was owned by a parallel worktree while it was written. A rename, nothing else.
  - **Still to do: tear down `CP-07-CORPUS-40K` and re-run.** The 40 000 drafts are still in the
    PST; the manifest is 40 002 lines and a copy is outside the guest. Teardown deletes by
    EntryID allowlist AND tag, and now reaches Drafts.
  - **The date verdict from that run proves nothing and must not be quoted.** The probe reported
    `readBack` correct with `daslIn=False`, which reads as "the date does not drive selection" -
    but the item was in Drafts while the probe queried the Inbox's table, so "not in this folder"
    explains it equally well. The two failures were indistinguishable in the output. The probe now
    settles placement first and builds its date probe with the placement that verified, so a
    re-run isolates the question.
  - **The one thing that must be settled first, before any of it is worth doing:** whether that PST
    accepts back-dated mail at all. `MailItem.SentOn` is read-only in the object model, and an item
    created straight into a folder is UNSENT, which some stores date themselves. `corpus-probe`
    settles it empirically - it writes one throwaway item per method, re-opens it by EntryID, reads
    `ReceivedTime` back, and then asks a DASL date restriction on either side of the instant whether
    it selects the item - and `corpus-build` refuses to build an undated corpus unless
    `--allow-undated` says so in as many words. **An undated corpus would make both windows select
    the same population while looking exactly like a good corpus**, which is why the refusal is the
    default rather than a warning.
  - **A product gap fell out of it, recorded as H3 in `Docs/completeness-gaps.md` and OPEN.** The
    sweep restricts on `(datereceived >= X) OR (date >= X)`, so mail carrying neither property is
    selected by NO window - absent from the freshness tier rather than mis-dated, and absent
    however wide the window is opened - while `sweep.foldersSwept` still counts the folder and
    `freshness` still says `live`. Real users hit this with imported, copied or restored mail.
    The filter is code and is not in doubt; the supporting observation is confounded by the
    placement fault above, and the row says so.
  - **The blocker for the 180 s proposal, found while writing the plan and not yet acted on:**
    `SearchBudgetMs` is `SearchIndexTimeoutSeconds * 1000 + SweepBudgetMs`, and T1
    `BudgetCompositionTests.SearchBudget_IsComposedFromItsPartsAndFitsTheOperationDeadline` asserts
    that sum fits inside `ComOperationBudgets.OperationDeadlineMs` (120 s). (That test is now
    `...FitsTheFreshnessDeadline` and names the sweep's own class - see the RESOLVED row below.) At 180 s the sum is
    195 s and that test fails before anything reaches a mailbox. Anything above roughly 105 s moves
    the operation deadline too, and with it the child work budget and `ExhaustiveTimeBudgetMs`. Decide
    the shape of that change before measuring, so the measurement is aimed at the right question.

- [ ] **Verify the three folder-walk reporting fixes against a live profile - the COM half none of them can reach from T1.**
  G2, G3 and G4 of `Docs/completeness-gaps.md` were closed on 2026-08-18 and are pinned by T1
  `FolderWalkReportingTests` (21 tests, driving the real `MailService` through a stand-in session
  and index client; mutation-checked - removing any one of the three fix lines fails 4 of them).
  What T1 owns is everything ABOVE the COM call, which is where the whole defect lived, since all
  three drops were decisions taken there. What it cannot produce is the COM failure itself:

  - **G2 needs a store whose `DisplayName` read throws.** Never observed on any machine here; it
    was found by reading the `catch` that swallowed it. Nothing in the repo knows what actually
    provokes it - a damaged profile entry, a data file that will not open, a store mid-removal are
    guesses. Worth trying: mount a PST, then rename or delete the file underneath Outlook while a
    session holds it. What to confirm read-only: the store appears in `list_folders` under
    `(unnamed store N)` with `nameUnreadable: true`, an unscoped `search` reports
    `sweep.storesUnnamed`, hits from it carry the label as their `store`, `outlook_health` lists it
    (via the same COM store list, so it should now reach `index.perStore[].inLocalIndex: false`),
    and `search(store: "(unnamed store N)")` is refused with the placeholder message rather than
    the typo one. **Also unverified in the real world:** whether a store that will not name itself
    will still answer `GetDefaultFolder` and `GetTable`, i.e. whether the sweep of it actually
    returns mail rather than four skips. The code handles both; only a live case can say which
    happens.
  - **G3 needs 10 000 folders in one profile, or a 65-level-deep tree.** Both are constructible in
    a test PST and neither exists here. The cheap partial check is a temporary build with the cap
    lowered (it is a `public const` on `MailService`, read at the call site) against the real
    profile: confirm `truncated: true`, `walkCapReached: true`, NO `nextOffset`, and the advice
    sentence - and that a store-by-store listing then returns the tree the capped call could not.
  - **G4 needs a delegate mailbox whose folder walk hits a bound**, i.e. G3's condition inside a
    shared mailbox. The dev profile has two delegate mailboxes indexing 11 and 23 folder paths, so
    the honest statement is that this flag has never fired on real data and cannot until the walk
    cap is reachable. The lowered-cap build covers it in the same pass: a delegate folder search
    should then report `scope.folderNamesTruncated: true`, `degraded: true`, and the INCOMPLETE
    SCOPE sentence.

  Read-only throughout - `list_folders`, `search`, `outlook_health`, `list_accounts`. No mailbox
  writes are needed for any of it.

- [ ] **Verify the sweep's sort-failure detection against a live profile - the one half of H2 that T1 cannot reach.**
  H2, G5, B2 and F3 of `Docs/completeness-gaps.md` were closed on 2026-08-18 and are pinned by T1
  `SearchCoverageClaimTests` (20 tests driving the real `MailService` through a stand-in session
  and index client, mutation-checked: five separate revert-one-line runs each fail exactly the
  tests that own that line). Three of the four are settled by that, because the whole defect lived
  above the COM call. H2 is not, and the gap is narrow and specific:

  - **`SweepFolder`'s new `out bool sortApplied` is set inside the `catch` around
    `Table.Sort`, and that catch has never been observed to fire on any machine here** - the
    defect was found by reading the swallowed exception, not by hitting it. So the value the whole
    row turns on is produced by a line no test executes. What IS pinned: the flag's journey across
    the process boundary (`ComHostProtocolTests.ComSweepResult_CarriesTheUnsortedCappedFoldersAcrossTheWire`),
    its per-store filtering in `ApplySweepCounters`, the code split, and both advice sentences.
  - **What would provoke it is unknown.** `Table.Sort` needs the property present as a column, and
    the code adds `urn:schemas:httpmail:datereceived` to `Columns` before sorting, so the ordinary
    path cannot fail. Guesses worth trying, none verified: a folder whose `DefaultItemType` is mail
    but whose contents are not, a folder on a store mid-reconnect, or a search folder. A cheaper
    substitute is a temporary build that forces `sortApplied = false` and confirms the payload
    end-to-end on the real profile.
  - **What to confirm read-only**, once a folder can be made to both refuse the sort and exceed
    `SweepPerFolderCap` (200 items in the freshness window - see the `EmptyIndexSweepWindow` row in
    `Docs/magic-numbers.md` for how wide the window has to get): `sweep.itemCappedFolders` names the
    folder, `sweep.itemCappedFoldersUnsorted` names it too, `sweep.coverageGaps` carries
    `item_cap_unsorted` and NOT `item_cap`, and the advice contains the word ARBITRARY and neither
    "newest-first" nor "OLDEST".

  Also unmeasured, and cheap to settle on the dev profile while the above is open: how often the
  G5 probes now run. The trigger widened from "the merged answer was empty" to "the index tier
  returned no rows", which costs two TOP-1 statements per folder-scoped search that the index did
  not answer. It was accepted on the standing rule that completeness outranks speed, so the number
  is worth having rather than worth acting on.

- [x] **F2 DECIDED AND SHIPPED (uncommitted, 2026-08-19): the exhaustive scan is resumable.**
  The maintainer chose **(c) make it resumable**, and **(a) order the walk** came with it as its
  stated prerequisite rather than as an alternative. They also chose to leave `top` at 100 and rely
  on resumption, because payload is context and context is the scarce resource. What shipped:
  `ExhaustiveScan` enumerates its scope in the shared sibling order first (so `foldersTotal` is
  honest even when the walk covered four of thirty-two), then walks that list; a stop returns
  `exhaustive.nextToken` over walk state in the SERVER PARENT (`ExhaustiveScanCursors`); per folder
  the ladder is date cursor, validated ordinal, folder restart with EntryID suppression, and
  `position.resumeTier` says which paid. `Docs/completeness-gaps.md` F2 carries the full record.
  **Still needs a live profile** - the whole of `T2/LiveResumableScanTests`, which is the only tier
  that can prove a paged scan returns exactly what an unpaged one returns.

- [x] **SETTLED 2026-08-23, and the hypothesis held. `Table.Sort` had never applied.**
  `T2/LiveTableSortProbeTests` ran on the real profile: the namespace-qualified property was
  refused on 5 of 5 stores, so the freshness sweep had never sorted on any store for any
  user and its 200-item cap had always cut an arbitrary slice rather than the newest one.
  Fixed in `03a0857` with explicit-name fallback arrays. **What this entry says below is the
  pre-answer reasoning, kept because it records how the question was framed - read it as
  history, not as an open item.** Two consequences are still open and tracked separately:
  the 180 s sweep budget was measured while the sort was failing, so it describes broken
  behaviour and needs re-deriving; and the resumable scan's date rung is now the normal
  path rather than the lucky one.

  <details><summary>Original entry, superseded</summary>

- [x] ~~**Settle whether `Table.Sort` has EVER applied - run `T2/LiveTableSortProbeTests` and act on the answer.**~~
  **TICKED 2026-09-15. Superseded by the entry immediately above it**, which settled this on
  2026-08-23 and shipped the fix in `03a0857`. It had been struck through and left unticked, so it
  still counted as one of the file's open items and read, to anyone scanning for `- [ ]`, as a live
  question about the largest defect on the list. The two consequences that ARE still open - the
  180 s sweep budget measured while the sort was failing, and the scan's date rung - are tracked in
  that entry, not here.
  Potentially the largest single defect found on 2026-08-19, and it is unresolved rather than fixed.
  Microsoft's `Table.Sort` reference says a sort property may be referenced "by their explicit string
  names only; cannot reference properties by their namespaces". `SweepFolder` passes
  `urn:schemas:httpmail:datereceived`, which is a namespace. If the documentation holds for this call
  then the freshness sweep has **never sorted on any store for any user**, its 200-item cap has always
  cut arbitrarily, and the tier whose entire purpose is recent mail has been returning an arbitrary
  200 rather than the newest 200 - a completeness defect, not only a reporting one. It would also mean
  this session's reading of `item_cap_unsorted` ("the sort genuinely does not apply on that store") is
  wrong: it would not apply anywhere.
  - **Four read-only PowerShell probes could not settle it.** Every property form - the namespace
    form, `ReceivedTime`, the DASL proptag form, `SentOn` - and every argument shape, including the
    no-argument form, failed identically with `DISP_E_PARAMNOTOPTIONAL`. That uniformity is the tell:
    it is PowerShell late binding against the `Table` COM object, not Outlook's verdict.
  - **The probe is written and NOT run:** `T2/LiveTableSortProbeTests`, read-only, one table per
    store, both spellings, each in its own try/catch, printing a per-store verdict and a single
    ANSWER line. `Category=Live`, so it needs the configured dev machine.
  - **Two cheap things shipped alongside it, and one deliberately did not.** The `catch` that wrapped
    `Columns.Add` and `Sort` together is split, so `sortApplied: false` can say which failed; the
    folders where the column WAS added and `Sort` still threw are counted into
    `sweep.sortRefusedFolders`, which answers the question from ordinary telemetry (equal to the
    folders swept, everywhere, means the property name is the cause). **The sort call itself was NOT
    changed**, because changing it before the probe runs destroys the evidence.
  - **If the hypothesis holds:** change `SweepFolder`'s `Sort` to the explicit property name, re-check
    H2's advice sentence (it becomes true for the first time), and note that the resumable scan's date
    rung becomes the normal path rather than the lucky one. **If it does not:** `item_cap_unsorted` is
    correct as it stands and the scan will live on its ordinal and restart rungs on this profile.

  </details>

- [x] **DONE 2026-09-15 - both survivors are killed, one by moving the decision and one by reading
  the join out of the compiled IL.**

  **M27, the scan's cursor fallback - fixed by MOVING it.** `received ?? ComDateValue.FromItemValue(brief.ReceivedTime)`
  is now `OutlookComSession.ScanCursorDate(received, brief.ReceivedTime)` - pure, public, and driven
  directly by CI. Dropping the conversion, which was the defect the line was added to fix, now fails
  a test whichever end it is dropped at: inside the function (the value is wrong) or at the call
  site (the call is gone). **Corrected 2026-10-03 (Q95): that held only off UTC.** The test read the
  machine's own zone, where the conversion is the identity on a UTC machine - so on GitHub's runners,
  which are UTC, it failed against a correct product from the day it was added, and could not have
  seen a dropped conversion there either. The zone is a parameter now (`ComDateValue.FromItemValue(value, zone)`,
  `ScanCursorDate(table, item, zone)`, the old overloads passing `TimeZoneInfo.Local` and pinned by
  an IL read to do so), and the test names a zone of its own, UTC+07:13.

  **The two counter call sites - killed by an IL read, because moving them was not available.** A
  stand-in harness for the whole of `SweepFolder` was considered and REFUSED on 2026-08-24, and that
  refusal stands: the more faithful the fake, the more you test your model of Outlook rather than
  Outlook. So `T1/SweepSortWiringTests` asks the compiled assembly two questions instead - does each
  of the two walks still call `AddSortRefusal` exactly once, and is the flag negated on its way in.
  Three things make it honest rather than decorative:
  - **It self-tests.** The class compiles BOTH shapes into itself - the shipped one and the exact
    mutation measured to survive - and asserts the reader fires on one and not the other. A detector
    that silently stops detecting is worse than no detector; same discipline as
    `T1/LiveTierClockDriftTests`.
  - **It asserts it found something.** Checking only for the ABSENCE of a negation would pass
    vacuously on an empty set, which is the shape this repository refuses elsewhere. That assertion
    earned its keep immediately: the walks run inside `_runner.Run(() => ...)`, so the statements
    live in a compiler-generated display class and the declared method contains no such call at all.
  - **It says what it does NOT prove.** It proves the flag is not inverted on the way to the
    counter. It does not prove the walk computes the flag correctly - `SweepRefusalTelemetryTests`
    owns that - and a caller that computed the inversion further away would pass it.

  <details><summary>Original entry</summary>

  **The sweep's sort-refusal WIRING is still unguarded - measured on 2026-08-24, not assumed.**
  The decisions either side of it are pinned in T1 `SweepRefusalTelemetryTests` (20 tests) as of
  that day: `OutlookComSession.SweepSortWasRefused` (the refusal test), `AddSortRefusal` (the
  counter) and the single `BuildSweepResult` both sweep shapes now return through, which replaced
  two hand-copied seventeen-argument constructor calls. Re-running the mutation pass one at a time
  proves the gain rather than claiming it: **M13, M14, M20+M21 and M22 are KILLED**. Two survive,
  and both were re-measured rather than reasoned about:
  - **The two call sites that feed the counter.** Inverting the argument at both -
    `AddSortRefusal(tally.SortRefused, !sortRefused)` - builds clean and leaves all 2,099 tests
    passing. The DECISION is reachable now; the line joining it to the walk is not, because the
    walk is `SweepFolder` and no mailbox-free test can enter it.
  - **M27, the scan's cursor fallback** - `received ?? ComDateValue.FromItemValue(brief.ReceivedTime)`
    in `ScanSingleFolder`. Dropping the conversion, which is exactly the defect the line was added
    to fix (a local instant handed to a cursor named Utc), also leaves the suite green. The VALUE
    is pinned - `ComDateValueTests`, and `SweepSortMutationTests.ARowDate_IsReadThroughTheSharedTableHelper`
    - but the fallback's own choice is not.

  What either would need is the same thing, and it was **considered and refused on 2026-08-24**: a
  stand-in harness for the whole of `SweepFolder`. The maintainer's reasoning is worth keeping -
  the more faithful the fake, the more you end up testing your model of Outlook rather than
  Outlook. The substitutes this file already names elsewhere apply: a temporary build that forces
  the branch, or a live run. In the field the check is unchanged - `sweep.sortRefusedFolders`
  reads zero on a healthy profile - which is what the extraction protects.

  </details>

- [ ] **Verify the exhaustive scan's depth guard against a live profile - the half of F4 that T1 cannot reach.**
  F4 was closed on 2026-08-18 and is pinned by T1 `ScanDepthAndSweepScopeTests` end to end from
  `ComExhaustiveResult` to the payload, plus the process-boundary round trip in
  `ComHostProtocolTests`. What no test executes is the guard itself: `if (depth > FolderWalkDepthGuard)`
  needs a folder tree more than 64 levels deep, which no CI runner and no real mailbox has. The same
  shape as H2's `sortApplied`, and the same cheap substitute applies - a temporary build with the
  guard lowered to 2 or 3, then one read-only `exhaustive: true` search of a store with any nesting
  at all, confirming `exhaustive.depthLimitReached: true`, `depth_limit` in
  `exhaustive.coverageGaps`, `freshness: "partial"`, `degraded: true`, and an advice sentence
  naming the guard's value. Worth pairing with the lowered-cap build the G3/G4 item above already
  asks for; both are read-only and neither needs a mailbox write.

- [x] **Settle C5 (`Docs/completeness-gaps.md`) - `thread`'s `store` narrows the evidence its own coverage code is computed from.**
  Found while closing C4 and recorded rather than fixed, because the fix changes which rows come
  back. A `store` on `thread` scopes the index query, and the store is auto-derived from the
  referenced hit when the caller passes `id` without `conversation_id` - so on those call shapes the
  index rows can only ever name one store and `unwalked_store` cannot fire, leaving a member in a
  second INDEXED account both absent and unreported. C4's fix covers the unindexed half of this
  (it reads Outlook's store list rather than the index rows). The candidate directions and their
  trade-offs are on the C5 row; the coherent one is to stop scoping the conversation query at all,
  since `thread`'s `store` is documented as a speed hint rather than a filter - which is exactly
  C3's own reasoning for allowing it to widen.
  **DONE 2026-08-23 on the maintainer's decision, which was none of the three listed: derive the
  warning from Outlook's store list on the scoped shapes too, exactly as C4's fix does.** So the
  scope is still applied and the same rows still come back - it is a reporting fix, which is why it
  could be taken without the acceptance the "changes which rows come back" note was waiting for.
  `live.storesNotQueried` + `unqueried_store` + `scopeStore` + `scopeStoreDerived`; T1
  `ThreadScopedStoreTests`. See the C5 row for what each field says and why the remedy differs by
  how the store arrived.

- [x] **Decide whether `thread` should apply a store scope it DERIVED (C5's remaining half).**
  C5 is closed on reporting, and the underlying behaviour is untouched: a caller who passes `id`
  alone still gets a lookup narrowed to that hit's store, so a member in a second indexed account is
  still ABSENT - now named as unqueried rather than unmentioned. Three directions:
  - **(a) Leave it.** Defensible: the narrowing is a real speed win on a large profile, the payload
        now says it happened, and the remedy (pass `conversation_id` beside `id`) is one argument.
        The cost is that the default call shape returns a partial conversation on every multi-store
        profile, and `unqueried_store` therefore fires often enough to blunt it.
  - **(b) Stop scoping when the store was DERIVED; keep scoping when the caller named one.** The
        distinction the code already draws for the advice (`scopeStoreDerived`), applied to the
        behaviour: nobody asked for the narrowing, so do not apply it. `unwalked_store` then works
        as designed on that shape - it makes the STRONGER claim off index rows that can finally name
        the other store - and `unqueried_store` goes quiet unless a caller chose a scope. Costs one
        unscoped `ConversationID` query per `thread` call.
  - **(c) Stop scoping the conversation query entirely**, using `store` only to order results. The
        original TODO's preference and C3's own reasoning (`thread`'s `store` is a speed hint, not a
        filter). Widest and simplest to explain; pays the unscoped query on every call.
  Recommendation: **(b)**. It removes the defect exactly where nobody asked for it, keeps the hint
  a caller explicitly chose, and leaves the reporting that now exists to cover the case it keeps.
  **DONE 2026-08-24 on the maintainer's decision: (b).** Only a store the CALLER named resolves to
  an index scope; a derived one is still derived (the hit has to be opened anyway to recover the
  conversation id) but is no longer applied. Verified rather than assumed: `unqueried_store` now
  fires only where a caller chose a scope, and `unwalked_store` makes its stronger claim off index
  rows that can finally name the other store. `staleness` widens with the lookup for the same
  reason. T1 `ThreadDerivedStoreScopeTests` (8 tests, four of which fail on the old behaviour);
  `ThreadScopedStoreTests.ADerivedStore_NoLongerNarrowsTheLookup` replaces the test that pinned it.
  **What it left behind was settled on 2026-08-24, on the maintainer's decision: (c), give the
  field its true new meaning.** `ScopeStoreDerived` was structurally unreachable as written - a
  scope exists only when the caller named one, and a named store is not derived - so it could
  never appear in a payload and the "pass conversation_id instead" advice branch could never
  print. It now means **a store WAS derived and deliberately NOT applied**, which is the same
  fact from the other side and is still worth a caller's while: it explains members from accounts
  other than the referenced hit's, and it says where the narrowing went for a caller who wanted
  it. It is purely informational and carries no advice sentence - nothing was narrowed, so
  nothing is missing - and `DescribeThreadCoverage` lost the flag parameter along with the second
  `unqueried_store` remedy, which escaped a narrowing that no longer happens. The field's meaning
  moved in `McpServer/README.md` and on the C5 row with it. T1 `ThreadDerivedStoreReportingTests`
  (2 tests, including a signature pin so the dead branch cannot return) plus the payload half in
  `ThreadDerivedStoreScopeTests`.

- [x] **Decide what to do about the freshness-sweep cache being unreachable for UNSCOPED searches.**
  Found 2026-08-23 while pinning E3, and verified against the history rather than inferred:
  `MailService.ResolveSweepWindows` sets the unscoped window base to `DateTime.UtcNow -
  EmptyIndexSweepWindow`, and that value is the sweep cache key (`SweepCache.TryGetUsable` compares
  `BaseGapStartUtc` for exact equality), so no two unscoped searches ever share a key and none of
  them can hit. Before `c515565` the key was `staleness.NewestIndexedReceivedUtc ?? now-7d`, i.e.
  the stable profile frontier, so it hit. A store-SCOPED search still keys on its own frontier and
  caches correctly. **Cost, not correctness** - every unscoped search now pays a full COM sweep,
  which is the expensive one (`SweepBudgetMs`), and it errs toward sweeping live, so nothing is
  reported wrongly. It also means E3's exposure today is store-scoped searches only. Directions:
  - **(a) Key the unscoped cache on the profile frontier again** (`staleness.NewestIndexedReceivedUtc`),
        keeping the wall-clock value for the FALLBACK window it was introduced for. Restores the
        pre-`c515565` behaviour; the two roles that got conflated are separated rather than merged.
  - **(b) Round the wall-clock fallback to the TTL** (e.g. to the second) so successive calls inside
        one window share a key. Cheap, but it makes the key a function of when you called, which is
        the shape that produced this.
  - **(c) Leave it and delete the unscoped half of the cache**, so the code says what it does. The
        honest version of the status quo, at the cost of the iterate-fast behaviour D34 exists for.
  Recommendation: **(a)**. Measure the sweep cost on this profile before and after - the same
  measurement the sweep-budget re-measure item above needs anyway.
  **DONE 2026-08-24 on the maintainer's decision: (a).** The two roles are now two fields on
  `SweepWindowPlan`: `FallbackBaseUtc` (the WINDOW, still `UtcNow - EmptyIndexSweepWindow`) and
  `CacheKeyBaseUtc` (the KEY, the frontier of the scope being searched). Reuse stays sound in the
  only direction that matters - the wall clock moves forward, so a later request's fallback window
  starts LATER than the entry's and the entry covers a superset of it, bounded by the 10 s TTL -
  and a profile with no frontier at all still keys on the wall clock and still sweeps live every
  time. T1 `SweepCacheKeyTests` (7 tests; two of them fail on the old key, the other five are the
  guards that keep this a cost fix). **Still unmeasured, and the reason the row asked for it:** the
  before/after sweep cost on the real profile. Nothing here changes what is swept, only how often.

- [x] **RESOLVED 2026-08-24 on the maintainer's decision: (c). The freshness sweep has its own
      COM-host operation class, and `SweepBudgetMs` is 600 s.** The maintainer's decision on 2026-08-23 was to set
  `MailService.SweepBudgetMs` to a 600 s CEILING now and narrow it later from VM measurements,
  because the current 180 s was derived from a measurement taken while the sweep's sort was
  silently failing (`03a0857`) and therefore describes broken behaviour doing different work.
  **The number was not applied on 2026-08-23**, because the ladder above it could not hold it and
  the resolution was not that session's to pick; the record of why is kept below because it is what
  the class exists to answer. It IS applied now - see the DONE note at the end of this row.

  The arithmetic, verified by running the suite at each value rather than by reading:
  - `SearchBudgetMs = SearchIndexTimeoutSeconds * 1000 + SweepBudgetMs`, so a 600 s sweep makes it
    **660 s**. T1 `BudgetCompositionTests.SearchBudget_IsComposedFromItsPartsAndFitsTheOperationDeadline`
    requires that to fit inside `ComOperationBudgets.OperationDeadlineMs`.
  - `ComHostPolicy.TimeoutIndicatesUnresponsiveness` treats a caller budget **at or above** the
    class deadline as a hang detector, so at 600 s against a 300 s class deadline an ordinary slow
    sweep starts counting toward the breaker again - the outage
    `BudgetCompositionTests.OnlyAHangDetectorExpiring_CountsTowardTheBreaker` exists to prevent.
    Both tests fail at 600 s; nothing else does.
  - So `OperationDeadlineMs` must be **>= 660 s**. But T1 also requires
    `ExhaustiveScanDeadlineMs > OperationDeadlineMs` - the exhaustive class exists precisely
    because it is longer than the ordinary one - and that is frozen at **615 s** pending its own
    unrun measurement (step 5 of `corpus-measurement-plan.md`). `660 <= X < 615` has no solution.
  - The largest sweep budget the CURRENT ladder admits is **554 999 ms** (with
    `OperationDeadlineMs` at 614 999 ms, one millisecond under the exhaustive class); a round
    **540 s with `OperationDeadlineMs` at 600 s** passes all 2,039 tests, checked by running them.

  This is the same shape as the blocker recorded against the 180 s proposal further up this file,
  which was resolved by raising `OperationDeadlineMs` from 120 s to 300 s. The difference is that
  there is now a second class above it. Directions:
  - **(a) Raise `ExhaustiveScanDeadlineMs` with the sweep** - e.g. sweep 600 s, `OperationDeadlineMs`
    675 s, exhaustive 690 s. Keeps the decided number and the class ordering. The cost is that the
    ordinary hang detector, which is what reclaims a wedged Outlook for `read`, `move_mail` and
    every other tool, becomes 11+ minutes - and `UnresponsiveTimeoutThreshold` is 2, so ~22 min to
    fail fast. It also moves a constant that is the subject of an unrun measurement.
  - **(b) Take 540 s now** (`OperationDeadlineMs` 600 s, exhaustive unchanged at 615 s). Ships a 3x
    raise today, touches nothing frozen, and 540 s is still 45x the 12 s-per-store figure the
    current number was extrapolated from. The cost is that it is a clamp, not the ceiling that was
    decided, and the ordinary hang detector still goes to 10 min.
  - **(c) Give the freshness sweep its own operation class**, as the exhaustive scan has
    (`ComHostOperationClass.FreshnessSweep` + its own deadline). Then the sweep can have 600 s, the
    ordinary hang detector stays at 300 s for every other tool, and the breaker rule compares the
    sweep against its own class. This is the structurally correct answer and the one the per-class
    mechanism was built for - it is also the largest change, touching `Core/Com` and the supervisor,
    and `SearchBudgetMs`'s pin would have to name the sweep's class rather than the ordinary one.
  - **(d) Decouple `SearchBudgetMs` from the class deadline.** It is a `const` that is never
    dispatched - the only real dispatch on the search path is the sweep itself - so the pin is a
    coherence claim ("no ordinary tool call outlives the hang detector") rather than a mechanism.
    Weakening it would let `OperationDeadlineMs` sit at 610 s with a 600 s sweep. Cheapest, and the
    least honest: it removes the check that caught this.
  Recommendation: **(c)**, with **(b)** as the thing to ship first if the sweep budget is wanted
  before the class work. **(d)** should not be taken; **(a)** should not be taken until the
  exhaustive-scan measurement has been run.

  **DONE 2026-08-24: (c).** `ComHostOperationClass.FreshnessSweep` is the fourth deadline class,
  built to the exhaustive scan's precedent. The ladder is now `FreshnessSweepWorkBudgetMs` 585 s <
  `FreshnessSweepBudgetMs` 600 s < `FreshnessSweepDeadlineMs` 675 s, with the class deadline derived
  as `SearchBudgetMs (660 s) + ResultReturnHeadroomMs` rather than picked. `SweepBudgetMs` and
  `ThreadWalkBudgetMs` are that one constant; `SearchBudgetMs` is 660 s and its pin now names the
  sweep's class instead of the ordinary one. **`OperationDeadlineMs` (300 s) and
  `ExhaustiveScanDeadlineMs` (615 s) did not move at all** - which was the point, and is now
  asserted rather than assumed: T1 `FreshnessSweepClassTests` walks `IOutlookSession` by reflection
  and requires every operation outside the three long classes to resolve to exactly 300 s, by
  value. `thread`'s conversation walk joined the sweep's class because it already shared the
  sweep's budget, and a budget judged against the wrong class is the breaker outage moved to
  another tool. The classification itself moved out of `RemoteSessionProxy`'s private
  `ClassifyOperation` - a `DispatchProxy` line no CI test can execute - into
  `ComOperationClasses.ClassOf` in `Core/Com`, which is what makes the guard above possible at all.
  **Still open, and unchanged by this:** the sweep cost has never been measured with the sort
  working, so 600 s is a ceiling rather than a budget. The row below on re-measuring it is the one
  that narrows it.


- [x] **Decide what the test VM is FOR. Settled 2026-08-24: the answer is "nearly all of it", and
      the "96 of 115 cannot move" figure was an artefact of how the tier was labelled, not a fact
      about the machine.** The `LiveTier` axis is deleted; `Requires` is declared per method; the
      bucket is computed from it. Measured after the pass: **127 live methods, 121 select onto the
      VM, 6 cannot** - the six that need a delegate mailbox, which no test machine can be given.
      The old 96 came from two compounding mistakes: a hand-maintained `LiveTier` that had to agree
      with `Requires` and could disagree, and CLASS-level `Requires` that read as the union of
      everything any method in the class needed. See `Docs/live-tier-on-the-vm.md` section 5. The
      dummy account and the SMTP-shaped hub name below are DECIDED and part of the VM build, not
      open questions; the last two directions are recorded as rejected.
  - [x] **DONE 2026-09-15 - the dummy mail account is BUILT, by script, with no GUI and no paid
        component.** ~~DECIDED and part of the build~~ - and now made: on a guest built entirely by
        script, `Accounts.Count=1`, `Account[1].SmtpAddress='tier@vm.invalid'` (`AccountType=2`,
        POP3), `DeliveryStore` bound, and `DeliveryStore.GetDefaultFolder(Drafts)` resolving. Every
        property `NewDraft` resolves an account by now resolves, so `Requires=MailAccount` is a real
        VM capability rather than a planned one. The route is a PRF that does NOT name a PST
        service: removing it lets Outlook mint the account's own delivery store, and a store Outlook
        mints is a store Outlook BINDS - the one step a text file cannot perform. See `25f0b7d`.

        **The catch is narrower than it was recorded.** The corpus generator still refuses to run
        unless the profile has no accounts whatsoever (`CorpusSafety.EvaluateProfile`, no override),
        but that no longer dictates an irreversible order: `/PIM` creates an account-less profile on
        Office 2024 (`accounts=0`), so an account-less profile is something a build can ask for
        rather than something it must preserve.
  - [x] **DONE 2026-09-15 - the hub store CAN be named as an SMTP address, and the way to do it is
        scripted.** ~~Cheap to try; unknown whether Outlook tolerates it - the one piece of the VM
        shape that is still unproven.~~ Four research passes had flagged this as the highest-risk
        unknown in the whole profile plan, because `Store.DisplayName` is read-only and the
        documented `PropertyAccessor` workaround on `PR_DISPLAY_NAME_W` is widely reported blocked.
        **Measured (`70a722d`): renaming the store's ROOT FOLDER does carry through**, `@` included -
        root `'Outlook Data File'` → `'tier@vm.invalid'`, `Store.DisplayName='tier@vm.invalid'`, and
        the account afterwards still reports `SmtpAddress='tier@vm.invalid'`
        `DeliveryStore='tier@vm.invalid'`, so the rename does not break the binding that made the
        account usable. `Testbed/guest/Rename-OutlookStore.ps1` does it and re-fetches the store from
        the collection to verify rather than trusting the object it wrote through.
  - REJECTED: **accept a 19-test subset and stop.** The subset was never 19 tests' worth of
        coverage; it was a mislabelling. 121 of 127 select onto the machine as built.
  - REJECTED: **relax the tests instead of the machine** - making the account-count and
        store-count assertions read from the settings would weaken exactly the assertions that
        catch a misconfigured profile, and it is no longer needed to move tests.

- [ ] **Add the second PST to the test VM - it is what makes the count tripwire mean anything
      there.** The tripwire exempts the hub store, so a machine whose only store IS the hub gives
      it nothing to watch: it will census, report zero failures, and be structurally incapable of
      reporting anything else. Recommended layout and the reason are in
      `Docs/live-tier-on-the-vm.md` section 2.3. Add it through Outlook's own UI (File > Account
      Settings > Data Files > Add) rather than a script - creating stores is not something the
      tested helpers do, and mailbox mutation from ad-hoc shell code is the thing that once
      destroyed real mail.
      **2026-09-24:** the store is named as an `.invalid` address now (`bystander@vm.invalid` in the
      example), because a small store is found in the index only through mail addressed to it, and it
      gets the generator's bystander population (next item). Adding it by script has been permitted
      on a guest since 2026-09-15, and attaching it to the second profile while still empty since
      2026-09-24 - `Docs/live-tier-on-the-vm.md` §2.6 draws both lines.

- [ ] **Put a few hundred items in the SECOND store, not the corpus, or the identity half of the
      count tripwire is never exercised.** The identity budget is 500 items per folder and 3,000
      per store, so a small store is walked item by item and a corpus is not: all four populated
      corpus folders (Inbox 10,912 / Sent 4,964 / Deleted 2,467 / Junk 1,663) are above the
      per-folder limit and fall back to counts. Note also that the corpus store must be the HUB -
      the scans and sweeps that need nothing but an Outlook all target the hub and take a "corpus
      too small" early return against an empty one - so the second store is the only one the
      tripwire can watch anyway.
      **TOOLING DONE 2026-09-24 (Q70); the build is a guest step and has not run.** The generator
      now builds it: `corpus-build --population bystander` puts 300 tagged, deterministic items in
      the bystander - every folder inside the identity budget, two of them populated subfolders of
      the Inbox - and `--population hub` gives the hub a 56-item population of its own, so the
      "corpus too small" early returns above no longer need the corpus to be the hub.
      `Docs/live-tier-on-the-vm.md` §3b is the procedure. Close this once a guest's census reads the
      bystander item by item.

- [ ] **UNTESTED: what an ADVISED EVENT SINK leaves inside Outlook when its COM host is killed.
      Two of the three nominated mechanisms were measured on 2026-09-15 and both came back
      negative; the third cannot be created from PowerShell, so it is the one gap left.**

      **Measured on the test guest, 2026-09-15.** A holder process was killed with
      `TerminateProcess` - the same call `ComHostSupervisor` makes - and then a fresh client was
      timed against the same Outlook instance:

      | Holder held before being killed | Fresh client afterwards |
      | --- | --- |
      | `Application` + `NameSpace` + `Folder` | `CreateObject` 0.37 s, `GetDefaultFolder` 0.05 s |
      | the same **plus a pin `Explorer`** (never displayed, never `Close()`d) | `CreateObject` 0.37 s, `GetDefaultFolder` 0.05 s, `explorers=1` |

      **Neither reproduced anything.** A killed holder's references do not block, delay or
      otherwise inconvenience the next client, with or without a pin.

      **THE NINE-MINUTE COM BLOCK THAT STARTED THIS WAS NOT REPRODUCED AND REMAINS UNEXPLAINED.**
      It was produced by throwaway probes, not by the product, and it **must not be cited as
      evidence about the kill path** in any direction - not as a reason to change the kill, and
      not as a reason to trust it. `Docs/autonomous-session-log.md` records "COM references
      orphaned by two earlier probes" as the only surviving explanation; the trials above are the
      direct test of exactly that, and it failed, so that paragraph is superseded and the cause is
      open. Nothing about `ComHostSupervisor`'s kill was ever implicated.

      **The pin leak is real, and it is a nuisance rather than a hang.** The orphaned `Explorer`
      **persists and is visible to the next client** (`explorers=1`), and `OUTLOOK.EXE` stayed up
      throughout. So a host killed while holding a pin leaves an invisible window behind: a slow
      accumulation over many kills, and an irritation to a human who then tries to exit Outlook
      and finds it will not go. It is not a wedge and it is not why anything blocked. Note also
      that **in the first trial `OUTLOOK.EXE` survived the holder's death with NO pin at all** -
      which weakens the pin's own justification, since the pin exists to keep Outlook alive.

      **DECIDED 2026-09-15: do not chase the sink now.** It is the only one of the three where a
      pointer is handed **into** Outlook rather than held by us, which is why it is worth testing
      at all - but it cannot be created from PowerShell, so testing it means deploying something
      that can, and the new guests are about to have exactly that deployed anyway. **Fold it into
      commissioning**: the real COM host lands on each guest as a build step, and
      `McpServer/OutlookAI.McpServer.Tests/T3/ComHostSupervisionLiveTests.cs` already drives the
      timeout / kill / respawn path there.

      **The experiment, concretely, so nobody has to redesign it:**

      1. **Start from a freshly restarted guest.** Not a convenience: the two trials above only
         mean anything because no earlier probe's orphaned state was left on the machine, and the
         nine-minute block itself is now believed to be orphaned-state contamination of some kind.
         Assert `OUTLOOK.EXE` is not running before anything binds COM.
      2. **Connect the real COM host**, so a genuine advised event sink is registered - the thing
         PowerShell cannot produce.
      3. **Kill it with `TerminateProcess`** - `Process.Kill`, the supervisor's own path, not a
         graceful shutdown. A graceful exit unadvises and proves nothing.
      4. **Time a fresh client's `GetDefaultFolder` under a watchdog.** The watchdog is the point:
         the failure mode being looked for is a call that never returns, so a bare stopwatch
         cannot record it. Bound it, and record the bound as the result when it expires.
      5. Record `explorers=` and whether `OUTLOOK.EXE` survived, the same two observations the
         trials above took, so the three mechanisms stay comparable.

- [ ] **Live-only, and unguarded by any non-live test: three decisions inside the count tripwire's
      verification.** Established by construction rather than by mutation, because they sit behind
      a COM census that no CI test can execute: `CollectionFinished`'s early return on `NotLast`;
      the keep-alive release and the `_verified` latch in `Verify(final)`; and the key-based
      intersection in the confirmation census. The KEY itself is pinned in
      `T1/StoreCountTripwireTests`; the code that uses it is not. The cheap substitute is the same
      one this file already records for `sortApplied`: a temporary build that forces the branch.
      **Narrowed 2026-08-24:** the intersection moved out of `Verify` into `T2\TripwireRetryLadder`
      and is now pinned by `T1/TripwireRetryLadderTests` against a fake census source, bounds and
      reporting included. What is left live-only is the LiveRetrySource wiring around it - the
      three censuses it takes, the 30 s waits, and the collections it names as implicated.

- [ ] **Watch for the count tripwire firing on a PST's Junk folder.** The census marks self-pruning
      folders by asking the store for its default Deleted Items, Junk and sync-issue folders. A PST
      may refuse `GetDefaultFolder` for Junk, in which case a generator-made "Junk Email" folder is
      an ordinary folder and a decrease in it FAILS rather than being noted. Nothing prunes it on a
      machine with no accounts, so this should stay theoretical - but if the tripwire ever fires on
      Junk, this is why, and the fix is to mark volatility by folder NAME as well as by default-folder
      identity.

- [ ] **Two live tests still degrade silently, and were left that way deliberately.**
      `LiveDraftTests.ArtifactSweep_AllThreeAccounts_ZeroTaggedRemain` and its `LiveSendTests` twin
      loop over `expectedStoreDisplayNames`, so on a machine with fewer stores they sweep fewer and
      still pass. **This got sharper on 2026-08-24 and is now the more urgent half of this entry:**
      both used to be `LiveTier=ProfileBound` and therefore never selected on a test machine, and
      both are now in the VM bucket (`Requires=MailAccount,MultipleStores,Transport`), so a VM run
      WILL schedule them and they will pass having swept whatever the machine happens to have.
      Changing a sweep assertion without a live run to check it was not a trade worth making
      unsupervised, so this is left for the first real VM run. The other two of the four
      (`LiveStaleIndexRowTests`, `LiveManageSignatureTests.DefaultAssignment`) now refuse on a
      Production profile.

- [ ] **Residual gaps left by the 2026-08-23 tier-3 classification pass.** `Category!=Live`
      no longer reaches a mailbox: eleven T3 tests that called `outlook_health`,
      `list_accounts` or `search` moved into `ComHostSupervisionLiveTests`,
      `OutlookAvailabilityLiveTests` and `OutlookHealthLiveToolShapeTests`
      (`Category=Live` + `Requires=OutlookInstance`), `McpStdioClient` now refuses those three
      tools unless a test declares them, and
      `T1/LiveTierInventoryTests.EveryStdioTestReachingOutlook_DeclaresIt` reads the
      declaration back out of the IL. **Confirmed by measurement 2026-08-24:** the full
      `--filter "Category!=Live"` runs 2,226 cases green on a machine with Outlook up, moving
      Outlook's own CPU by 0.19 s in 107 s and lowering its handle count - so the standing local
      `FullyQualifiedName!~Tests.T3.` half of the filter is no longer needed and CI's plain
      `Category!=Live` is safe for the whole suite. What that pass found and did NOT fix:

  - [ ] **`list_accounts` starts Outlook, and nothing in the tool layer stops it.** The
        supervisor's liveness verdict for `NotRunning` is `MayStart`, which calls
        `BeginWarmUp` and connects to `Outlook.Application` - so on a machine with Outlook
        installed but closed, a bare `list_accounts` launches it. `outlook_health` guards its
        own probe with `if (outlookRunning)`; `list_accounts`, `list_folders`, `read`,
        `search`'s sweep and every draft path do not. Correct for a shipped tool
        (S7/D17 permits the cold start); a hazard for a test tier, and it was reachable from
        the default run until this change. Decide whether the live tier should force
        `allowStartingOutlook: false` for the T3 stdio tests, which would need a server-side
        switch it does not have.
  - [ ] **Four T3 tests pass while asserting almost nothing on a machine with no Outlook**,
        each by an early `return` that is documented where it sits. They are not new and none
        is wrong, but together they are why "the CI tier is green" said less than it looked:
        `OutlookAvailabilityLiveTests.SearchAlwaysAnswers_AndSaysWhetherItIsComplete` (returns
        the moment `search` reports an error, which on an indexless machine is every run),
        `...ATransientOutlookState_AnswersFastAndCarriesRetryGuidance` (returns when Outlook
        is healthy, keeping only the timing assertion),
        `ComHostSupervisionLiveTests.NoComHostSurvivesTheServer` (returns when no COM host was
        spawned, keeping only the stdin-close assertion) and
        `OutlookHealthLiveToolShapeTests.OutlookHealth_CarriesTheFreshnessBlock_WithOrWithoutAnIndex`
        (skips the advice assertion when the index provider is unavailable). All four are now
        `Category=Live`, so the question is what the VM run should assert INSTEAD of returning.
        **The first three were decided and converted on 2026-10-03 (Q101)**: each return goes
        through `T2/LivePopulationCoverage` - a refusal on `Production`, a `PROVED NOTHING:` line on
        `Portable` - and the search test now fails on any error but an unreachable index, which it
        recognises by `outlook_health`'s own `index.provider` verdict. **The fourth is still as
        described**, and is the one left in this entry. Worth knowing before the next Production run:
        the transient-state test can only exercise its check while Outlook is starting, hung or
        unavailable, so on a workstation with a healthy Outlook it now FAILS by design; the server's
        `OUTLOOKAI_COMHOST_LIVENESS` override could make it force such a state instead, if that is
        ever preferred to the Q57 answer.
  - [ ] **The pin reads tool NAMES, not arguments.** `search`, `read`, `thread`, the draft
        tools, `move_mail` and the show-me tools all have a refusal that fires before any COM
        work, which is what the protocol-only half of T3 is built on - so they cannot be
        blanket-guarded, and a future test that calls one with arguments that DO reach Outlook
        would not be caught. A bounded exhaustive `search` is the realistic case.
  - [x] **`McpServer/README.md` said `LiveTier=Portable` was "19 of 115 methods".** Moot: the
        trait it counted no longer exists. **`McpServer/README.md` is owned by another worktree
        and was NOT edited here - it still describes the three-axis vocabulary and any
        `LiveTier` figure in it is now wrong.** The same applies to `Docs/measurement-gate.md`
        (line 96) and `Docs/vm-coverage-analysis.md` (line 817), both of which still print the
        `FullyQualifiedName!~Tests.T3.` filter as standing advice.
  - [x] **Three LIVE stdio classes named a guarded tool and never passed the client the contact
        token**, so `McpStdioClient` would have thrown on their first `tools/call` -
        `LiveMcpToolShapeTests.Status_Accounts_Folders_...`,
        `Phase3LiveMcpToolShapeTests.ShowMe_And_ExhaustiveSearch_...` and
        `Phase7LiveMcpToolShapeTests.Health_OverStdio_...`. Introduced with the guard itself and
        invisible because the live tier is in no CI run. Fixed, and the matrix in
        `LiveTierInventoryTests` gained a fourth verdict
        (`ReachesOutlookWithoutTheClientToken`) so it cannot recur.

- [x] **FIXED 2026-09-17. `RunSta`'s timeout did not stop the work it gave up on.** Found 2026-09-16 while fixing
      the corpus probes' delete residue, by reading the path an interrupted probe takes.
      `ComCorpusMailbox.RunSta` (`McpServer/OutlookAI.RemediationTools/ComCorpusMailbox.cs:1739`)
      runs its delegate on a dedicated STA thread and, when `thread.Join(timeout)` returns false,
      **throws `TimeoutException` and returns to the caller while that thread keeps running**
      (`:1766`). The thread is `IsBackground = true` (`:1755`), so nothing joins it and nothing
      cancels it: it holds its `Application`, `NameSpace`, `Store` and `Folder` references and goes
      on driving Outlook until the process exits.
      **What it costs.** For a read (`ReadStoreFacts`, `ReadProfileFacts` - 3 min) it is a leak. For
      a WRITE it is an abandoned COM session with no cleanup: `ProbePlacement` and
      `ProbeDateFidelity` carry a 10-minute timeout, and both create and delete mail. A probe
      abandoned at minute ten goes on creating throwaway items in a store the caller believes it
      has stopped touching, and the `finally` blocks that delete them run on a thread whose result
      nobody will ever read. The build itself passes `timeout: null` deliberately, so the worst
      case is bounded to the probes - but it is exactly the path that leaves items nothing can
      address. The residue sweep added on 2026-09-16 collects that litter on the NEXT probe pass,
      which is a mitigation, not a fix: it does nothing about the abandoned session still running.
      **What the fix would be.** Give the delegate a `CancellationToken` that the timeout trips, and
      have the STA body check it at its loop boundaries (per rung, per item) so it unwinds through
      its own `finally` blocks and releases its references. A thread cannot be safely aborted on
      .NET, and `Thread.Interrupt` only unblocks waits, so cooperative cancellation is the only
      route. Until then the honest alternative is to say so in the `TimeoutException` message:
      "the STA thread is still running and still holds Outlook references".

      **How it was fixed.** `ComStaRunner` (new, and deliberately COM-free so T1 can pin the whole
      protocol) replaces `RunSta`. A `ComStaCheckpoint` records a safe point AND answers whether to
      continue, and `Steps(source, what)` builds that check into the loop's own enumerator - so a
      corpus loop cannot be written without it, which is what stops the defect recurring rather than
      merely removing it. All eight call sites converted; write loops stop where the previous
      manifest line has already been persisted.
      **The reporting is the other half.** On expiry the runner cancels, WAITS a 60s grace, and then
      says which happened: acknowledged - unwound, released Outlook, "got as far as N 'build item'
      step(s)" - or NOT acknowledged, which prints *STILL RUNNING AND STILL HOLDS OUTLOOK REFERENCES*
      and says not to re-run. `Program.cs` exits **3** for the unacknowledged case and 1 otherwise,
      because "this failed" and "this failed and something may still be writing" invite opposite
      next moves.
      **And the trigger is separated from the work.** The bound was a total duration, so a cold
      Outlook start was charged against it - which is what actually expired on the guest twice on
      2026-09-16. `Startup` is now its own allowance ending at `BindNamespace`, and `Work` is a
      SILENCE bound reset by every safe point.
      **Still open, and it is a real gap:** what took over ten minutes on the guest that day is not
      known. The only timed cold start in this repo is 4.4s, so those two expiries were something
      slower than a normal start, and the 10-minute default is a stated ceiling rather than a
      measurement. The fix does not depend on the answer - it stops charging the start to the work
      bound either way - but the number is unvalidated against the failure that motivated it.
- [ ] **`corpus-reindex` → `corpus-teardown` silently loses rows whenever two scan rows share an
      ordinal.** Found 2026-09-16 while establishing what the census's duplicate-ordinal fault is
      actually for. `CorpusCommands.RunReindex` writes one manifest line per scan row, taking
      `row.Ordinal` straight through
      (`McpServer/OutlookAI.RemediationTools/CorpusCommands.cs:1073-1077` since the population work of
      2026-09-24, which also writes the created folders first; the item loop is unchanged), and `CorpusManifest.Parse`
      keys items by ordinal - `manifest._items[item.Ordinal] = item;`
      (`McpServer/OutlookAI.RemediationTools/CorpusManifest.cs:226`), and `Add` does the same at
      `:248`. So the second line for an ordinal **overwrites** the first, in memory, with no
      unparseable-line record and no count anywhere that a reader could compare against the
      "Wrote N entries" the command prints.
      **What it costs.** Reindex is the RECOVERY path for a lost manifest, and a duplicated ordinal
      is one of the two things it exists to recover from: a build interrupted between the COM create
      and the manifest flush re-creates that ordinal on the next run, leaving an orphan copy that
      only a scan can find. Reindex would find both copies, write both lines, and then hand
      `corpus-teardown` a manifest naming only one of them - dropping the orphan from the very
      recovery manifest that exists to catch it. Teardown's phase 2 re-scan would in practice still
      reach it, so the item is not permanently stranded; what is lost is the EVIDENCE, at the one
      moment somebody is looking for it. Bounded by how rarely a build is interrupted, which is why
      this is recorded rather than fixed.
      **What the fix would be.** Key the manifest by EntryID rather than by ordinal (the EntryID is
      what every delete is addressed with; the ordinal is only ever a label), or - smaller - have
      `Parse` and `Add` refuse to overwrite and route the loser to `UnparseableLines`, and have
      `RunReindex` print the duplicate count beside the total it already prints.

- [ ] **Retire v3 planning ignores** — once the local v3 planning files (`v3.MD`, `Docs/v3-probes/`) are no longer needed:
  - [ ] remove the "v3 planning documents" section at the bottom of `.gitignore`
  - [ ] delete the local plan-doc backup folder (location documented in v3.MD §0.8 D16 on the machine that holds it)
  - [ ] delete this TODO entry (and this file if empty)

- [ ] **Remove the 13 stale Agent-tool worktrees and their `worktree-agent-*` branches.**
  All 13 under .claude/worktrees are clean, unlocked and 0 commits ahead of master (0 to 107
  behind), so every commit they hold is on master already. Each still has a checked-out CLAUDE.md,
  which a session started or resumed there would load. Confirm no agent is running in one (the last
  writes were 2026-09-24 to 2026-09-27), then for each: `git worktree remove .claude/worktrees/agent-<id>`
  and `git branch -d worktree-agent-<id>`; `-d` refuses a branch that is not merged, which is the check.
  Added in 2.1.277: https://code.claude.com/docs/en/changelog#2-1-277
  Extended in 2.1.281: https://code.claude.com/docs/en/changelog#2-1-281
  Remaining differences: https://github.com/anthropics/claude-code/tree/main/mods/agents-md#where-it-still-differs-from-claudemd

- [ ] **Clean up old `.work` folders (`.work/g2-cp11b`, `.work/q81-addin-registration`, `.work/testbed-livetier-payload`, `.work/worktree-archive`).**
  Their copies and clones carry CLAUDE.md/AGENTS.md files. `.claude/settings.json` keeps them out of
  Claude's context (`claudeMdExcludes`), but delete what is no longer needed.
  Added in 2.1.277: https://code.claude.com/docs/en/changelog#2-1-277
  Extended in 2.1.281: https://code.claude.com/docs/en/changelog#2-1-281
  Remaining differences: https://github.com/anthropics/claude-code/tree/main/mods/agents-md#where-it-still-differs-from-claudemd

- [ ] **Move OutlookAI from MIT to the FSL-based licence BrowserAI carries.**
  Decided by the maintainer on 2026-10-01, in his words: *"Move both OutlookAI and the new library
  to the FSL based license BrowserAI has."* The new library is the shared MCP registration library
  that is being extracted from BrowserAI. Nothing in this repository has been changed for it: this
  entry is the whole of the change so far, added from the BrowserAI session on his instruction.
  **The licence to copy** is `LICENSE` in the BrowserAI repository: the Functional Source License
  1.1 (MIT Future License), modified to a five-year term. It is a bespoke variant, and its own text
  forbids the plain `FSL-1.1-MIT` identifier. BrowserAI names it
  `LicenseRef-BrowserAI-FSL-1.1-MIT-5yr` in its SPDX headers, so OutlookAI needs a name of its own
  in the same form.
  **What the move touches, to be checked when it is done:** `LICENSE`; the licence line in
  `README.md`; any licence field in the project files and in `Installer.iss`; source-file headers,
  if this repository wants them; and `CHANGELOG.md` under Unreleased, because the licence a user
  receives changes.
  **One thing to settle first.** Every release published so far went out under MIT. Decide whether
  the change applies from the next release or from a stated date, and say so in the release notes.
