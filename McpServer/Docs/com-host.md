# The COM host: why the MCP server runs Outlook in a child process

## The incident this exists to prevent

On 2026-08-15 two `search` calls each hung for the client's full idle timeout of 1800 s: no error, no
partial result. A probe with time limits got `tools/list` in 8 ms and `list_signatures`, which needs
no Outlook, in 0.1 s, while `outlook_health` gave no answer in 120 s and `search` none in 300 s. So
the process, the transport and the dispatch worked, and every tool that touches Outlook was dead, the
diagnostic one among them.

The wedged processes stood inside `OutlookComSession.Connect`, before any search logic: one in the
activation of `Outlook.Application`, one in a late-bound call on it. Outlook itself had stopped
servicing COM: a plain PowerShell `New-Object -ComObject Outlook.Application` blocked for over 60 s
too, with no dialog on screen. Against a healthy Outlook `outlook_health` took 1.0 s and `search`
6.2 s. The bad state was Outlook's; turning it into silence without end was OutlookAI's.

## The load-bearing constraint

**A blocked outbound COM call cannot be cancelled.** It has no timeout, no token and no abort. The
RCWs cannot be released either: `Marshal.ReleaseComObject` marshals into the same wedged apartment
and blocks in turn.

So a timeout inside the process only makes the *caller* give up. The STA thread stays blocked for
good and keeps its Outlook references, and after a few of those the process has to be ended anyway.

**The only way to reclaim a wedged COM call is to end the process that made it.** That single fact is
the whole architecture.

## Shape

| Process | Owns | Can block on Outlook? |
| --- | --- | --- |
| `OutlookAI.McpServer.exe` (parent) | stdio and JSON-RPC, the Windows Search queries, the merging of results, supervision, the signature tools | **Never** |
| `OutlookAI.ComHost.exe` (child) | the pumped STA thread, `Outlook.Application`, the pin Explorer, every late-bound call | Yes, and here that is safe |

**The contract is `IOutlookSession`.** The parent holds it as `RemoteSessionProxy`; the child
dispatches to it by reflection (`ComHostServer`, then `GatewayRoutingProxy`). So a method added to the
interface works on both sides at once. It still needs its place in `ComSessionOperations` - does it
only read, or does it change something - which T1 demands, and one in `ComOperationClasses` when its
deadline is not the ordinary one.

**The pipe** is a named pipe that the parent makes for one child. A frame is a 4-byte length and then
UTF-8 JSON (`ComHostProtocol`): a request with an id, an operation and its arguments; a response with
that id and the result, the values of the `out` parameters or the error; or one of two events, `ready`
and `outlookGone`. The length comes first because mail text is full of newlines, and a reader that
loses its place would be the same silent hang one layer down.

**The start.** The child is started by the first request that gets past the gate, or by the gate's own
warm-up (**Asking Windows first**). It finds the pipe's name and the parent's process id in its
environment. Connecting to the pipe and saying `ready` share one budget of at most 30 s
(`ComHostPolicy.HandshakeBudgetFor`). It connects to Outlook at its first operation, not before.

## Why the child has no internal timeouts

`PumpedStaRunner.Run` waits for its work item without a limit, on purpose: the child is not trying to
survive a wedge, it is trying to *be disposable* during one. A bound in there would bring back the
leaked thread that the process boundary exists to get rid of. What the child does bound is the waiting
between its calls: for Outlook to settle, for the start lock, for the next folder of a sweep.

The bound on a call lives in the parent, and its enforcement is `Process.Kill`.

## Supervision

`ComHostPolicy` holds the decisions as pure, total functions, so that T1 pins every branch with a
synthetic clock. Otherwise the behaviour that matters most could be seen only by wedging a real
Outlook.

- `DecideLiveness` - what Outlook's state, seen from outside, means for a request (**Asking Windows
  first**)
- `DecideBreaker` - closed / open / half-open (**Remembering, not just bounding**)
- `DecideDispatch` - dispatch / start-then-dispatch / refuse-backoff / refuse-unavailable
- `DecideInFlight` - keep-waiting / timeout-kill-child / fail-child-died / abandon-client-cancelled,
  where abandoning stops the waiting and never the deadline (Q179 (b), below); the deadline watchdog
  acts on it

The deadlines go by operation class (`ComOperationClasses.ClassOf`, `ComHostPolicy.DeadlineFor`), and
their values stand in `ComOperationBudgets`:

| Class | Deadline | What runs under it |
| --- | --- | --- |
| `Operation` | 300 s | every operation not named below |
| `Connect` | 180 s | the supervisor's own warm-up, which may start Outlook |
| `FreshnessSweep` | 675 s | the check of recent mail and `thread`'s walk; both hand in a budget of 600 s, and that one ends them |
| `HealthProbe` | 5 s | `GetProfileName`, the cheapest question. Short on purpose: health is asked when Outlook is wedged. Running out degrades its report and never fails it |

**One request is with the child at a time, and its deadline starts when it is sent.** Sent at once, the
others would wait in the pipe with their clocks running, and at a deadline the child is ended whatever
it is doing: `outlook_health`'s 5 s, asked during a longer call, could end a move or a draft in the
middle. So they wait in the server for their turn. A tool's call waits as long as the longest request
there is may take (`ComHostPolicy.LongestWaitFor`), and that wait is not taken off its own time. A call
whose caller set a limit waits no longer than that. A request whose wait is up before its turn gives up
(`OutlookBusyException`, `OutlookBusy` to the agent) and was never sent. The request in front goes on.

- **A request that only reads, for a caller with a limit,** counts its wait as part of it, so health's
  5 s stay 5 s. Its caller leaves when they are up; what it asked ends by itself or at its deadline.
- **A request that changes something** is waited for to the end once it is sent, and always gets the
  whole deadline of its class then (`ComHostPolicy.DeadlineAfterQueue`). What its caller had left
  after earlier steps is no reason to end a draft or a move half way.

A child that hangs is ended at the deadline of the request that hangs in it, and the next request gets
a new child.

**None of these deadlines is how long an agent waits** (question 265 (a)). A tool answers within 45 s:
with its result, or with a value that `wait_for_result` gives the result for, while the work goes on
to its own deadline (`Tools/RunningCalls.cs`, `McpServer/README.md`). A Timeout is then the result
under that value.

The check of recent mail has a class of its own precisely so that giving it ten minutes does
not give every other tool ten minutes: when its budget runs out the search is refused where mail
could be missing, and no other tool waits longer for it. Every other tool keeps a 300 s hang
detector. The ordinary budgets are sized against measurement rather than habit - on a real
5-store profile a whole-store 7-day sweep is 36.6 s and a scan of an Inbox with its
subfolders, a mode since removed, 66.5 s, so the previous 120 s was under 2x the slowest HEALTHY operation observed,
which is a second work limit rather than a hang detector.

**A request that fails does not fail the server.** The child is killed, the caller gets a structured
`Timeout` error, and the next call starts a new child. After three starts in a row that failed, no
child is started for 30 s (`StartFailureBackoffThreshold`, `StartBackoffMilliseconds`), so a broken
machine does not become a spawn loop.

**Not every expiry is evidence of a wedge** (`ComHostPolicy.TimeoutIndicatesUnresponsiveness`). A
caller that hands in a budget below its class's deadline - the check of recent mail, the thread walk,
the reads of a batch of moves - says how much of ITS work it will pay for. Running out of that says the
work was big, not that Outlook is deaf, so it does not count toward the breaker. Counted, two slow
searches on a large mailbox would have every COM request refused for 30 s.

A class deadline does count, the health probe always does, and so does a change that was sent, because
it runs on the whole deadline of its class. The kill and the new child come either way: nothing else
reclaims a blocked call.

## The kill, and why it is not the contradiction it looks like

At a deadline the parent calls `Kill(entireProcessTree: true)` on the child. In that same child
`PumpedStaRunner.Dispose` refuses to abort its STA thread, because a COM call could be mid-flight. Both
are right, and the difference is which process survives. `Thread.Abort` leaves a process RUNNING with
half-released COM proxies and a corrupted apartment: a broken child that still answers the pipe.
`TerminateProcess` takes the whole address space at once, and Windows tears down Outlook's references
to the dead client with it.

**OUTLOOK.EXE is never in the killed tree.** The only `Process.Start` on this path starts the COM host.
Outlook is COM-activated, so its parent is `svchost.exe`, as seen on a live wedge. The child itself
starts no process, so its job holds nothing else. This is the death of a client, and no store is left
half-written by it.

What the kill does cost is the caller's certainty, and that is answered where the caller can act on it:

- **A request that went down with the child** is told whether it may be repeated, from the same
  `ComSessionOperations` that the disconnect rebuild uses. For a read, retrying is safe; for a change
  the outcome is UNKNOWN, and the caller has to look first. "Retry it" over a killed `TrySendDraft`
  would be advice to send twice.
- **A killed send** says that the mail may be sitting in the Outbox and writes a `send_outcome_unknown`
  audit line. A `send` repeated with the same id reads that line and the draft's state, and answers
  `already_sent` for a mail that went out instead of sending it twice (Q257).
- **An orderly teardown** closes the pipe and waits before it terminates, so that the child can leave
  on EOF: `CleanExitGraceMilliseconds` (250 ms) when the child is replaced, with a caller waiting, and
  `ShutdownExitGraceMilliseconds` (2000 ms) when it still has Outlook to release (**Lifetime**). On the deadline path
  the process is already gone, and the wait costs nothing.

**There is no polite stop request, because a wedged child could not read it.** `ComHostServer.ServeAsync`
calls `Invoke` synchronously inside its read loop, so a stop frame would sit unread until the wedged
operation returned, which it never does.

## Remembering, not just bounding

Bounding each call is necessary but not sufficient. Measured against a genuinely wedged
Outlook on 2026-08-16, with per-call bounds already in place:

| tool | latency |
| --- | --- |
| `list_signatures` (no COM) | 0.0 s |
| `outlook_health` | 5.8 s |
| `list_accounts` | **120.2 s** |
| `search` | **120.2 s** |

Every request independently paid its full budget and spawned a child to rediscover what
the previous one had already established. Fifteen times better than 1800 s, and still bad:
the tenth search in a row cost two minutes to learn nothing new.

So the supervisor remembers. After two consecutive timeouts it refuses COM requests
immediately for 30 s, then allows one **cheap** liveness probe — `GetProfileName` on the
5 s health budget, not the caller's real request, because re-probing with a full operation
would make every cooldown expiry cost two minutes again. Any success closes it, so a user
who restarts Outlook is picked up automatically.

The freshness sweep also got its own budget: 600 s today, with a deadline of 675 s (it was 30 s
against the ordinary 120 s when this was written). It was sized as an *enhancement* to an answer
search already held from the index; since question 260 a search without it is refused where mail
could be missing. Healthy sweeps measure 0.5–6 s.

That budget was raised on 2026-08-19 against a measurement, and the measured tables in this
section are historical - they were taken at the budgets in force in August 2026, so the
absolute latencies below are the old numbers rather than what the same wedge would cost
today. On a purpose-built corpus (one unindexed PST, 20,000 items across the four
arrival-path folders, the 200-per-folder cap engaged) four sweeps of ONE store took 13.6 s,
11.8 s, 10.7 s and 11.9 s, so a five-store profile extrapolates to ~60 s - against a 30 s
budget. That is the measured explanation for a sweep timeout seen on a real profile, where
the supervisor then killed and replaced the host. The sweep also has an INNER budget now
(`MailService.SweepWorkBudgetMs`, the outer one less the return trip), checked at every
store and folder boundary, so expiry stops the walk and returns the folders it did cover
instead of discarding all of them.

Same machine, same wedge, after:

| tool | before | after |
| --- | --- | --- |
| `outlook_health` | 5.8 s | 6.1 s, then **0.1 s** |
| `search` | 120.2 s | 30.3 s, then **0.1 s** (3 indexed hits, `sweep.performed: false`) |
| `list_accounts` | 120.2 s | **0.0 s** |
| `list_folders` | — | **0.0 s** |

Verified not to latch: after the cooldown a 5.2 s probe ran, failed, and re-opened —
rather than either giving up permanently or paying a full budget again.

## Asking Windows first

Bounding and remembering still leave the first caller paying for what Windows already knows. So a gate
that needs no COM stands in front of every request (`ComHostSupervisor.GateOutlookLiveness`). Windows
tracks whether a window's thread services its message queue and says so in microseconds
(`IsHungAppWindow`, read by `OutlookLiveness`); `OutlookStartPolicy` adds whether Outlook has settled
since it started (next section). What the gate finds:

- **Not responding** - refused at once, as `OutlookUnresponsive`. No child spawned, no budget spent.
- **Starting, settling or closing** - a warm-up connects in the background, and a tool's call waits
  here, before a child has it, and looks again every half second (`InvokeWhenReadyAsync`, question 267).
  A start that hangs or fails ends the wait with its reason. `outlook_health` does not wait: it says that
  Outlook is starting. To an Outlook that is closing nothing connects, and what is connected lets go of it
  (**Lifetime**).
- **Not running** - that warm-up starts Outlook, at most once per 20 s
  (`AutostartCooldownMilliseconds`), and the call waits for it in the same way. While OutlookAI's setup
  runs nothing is started, and the answer is `OutlookUnavailable`. Reading a folder mail by mail
  (`ReadFolderRows`) starts nothing either and waits for no start
  (`ComSessionOperations.NeverStartsOutlook`): it can run beside the searches with nobody waiting for it.
- **Ready** - the request goes on, to the breaker and then to the child.

Measured on 2026-08-16 against a wedged Outlook, first call: `outlook_health` 0.6 s, `search` 0.2 s,
`list_accounts` 0.04 s. With the bounds and the breaker alone it was 5.8 s, 30 s and 120 s. Over 70
calls in a row and 12 at once started no COM host.

**Why a start has a cooldown.** That wedged Outlook was one OutlookAI had started itself, over COM, 39 s
after an earlier start. The suspected mechanism: a deadline killed the COM host, which was the last COM
client of an Outlook without a window; Outlook began to exit, and the next request started it again on
top of the one still leaving. That is inferred from the process and the event log, not proven by a
native stack.

`OUTLOOKAI_COMHOST_LIVENESS` forces the verdict, for the supervision tests, which run where no Outlook
is. `OutlookStartPolicy` is then not asked.

## Starting Outlook without racing its add-ins (2026-11-18)

**The trap: the hang of 2026-11-15** (`Docs/research/outlook-start-hang-2026-11-15.md`). A server
started `OUTLOOK.EXE -Embedding` over COM and within its first second logged on, opened the default
Inbox and read every store. In a COM start Outlook loads its add-ins at once and opens stores only when
asked. While it was opening an Exchange store for that call, the Teams Meeting add-in called back into
it from a thread-pool thread, and Outlook's main thread deadlocked on itself. Its every window was
hidden: the user could not see or close it, and every start of Outlook was handed to it. The
maintainer's decisions of 2026-11-18 follow.

**Settle before a mailbox is opened (Q175 (a)).** A connection opens nothing in an Outlook until it has
settled (`OutlookStartGuard.AwaitSettled`):

- it is at least 20 s old (`OutlookStartPolicy.MinimumAgeMilliseconds`);
- the add-in's start-up stamp is there (`HKCU\Software\OutlookAI\AddIn`: the process id, then the time,
  written last in `ThisAddIn_Startup`). An add-in from before the stamp is recognised by its tuning
  reconcile's time, and one that is not set to load is not waited for;
- its main thread is idle, and that is measured: the owner of Outlook's hidden `mspim_wnd32` window uses
  at most a tenth of a 500 ms sample and answers `WM_NULL` within a second.

The wait runs on the connection's STA thread and keeps its messages flowing
(`PumpedStaRunner.PumpedWait`). An Outlook that was not running is waited for AFTER `Outlook.Application`
is created, which starts it and opens nothing. One that was running is waited for BEFORE, because that
same call blocks with no limit against a hung Outlook. The wait narrows the race and cannot close it:
another add-in's own calls are outside OutlookAI's reach.

**One connection at a time (Q175 (e)).** Every chat runs its own server. A connection takes
`OutlookStartLock`, a mutex in the session's namespace, from before it looks whether Outlook runs until
it is connected. So of several servers asking a closed Outlook at once, one starts it and the others
wait, then attach. A holder that dies leaves the mutex abandoned, and the next connection says so in the
start log.

**A limit on "starting", and a record (Q176 (c)).** Past
`OutlookStartPolicy.StartingLimitMilliseconds` (120 s) an Outlook still without windows is reported as
not responding, and so is a connection that has waited that long in one start-up step. An Outlook that
responds but has not met every settle condition by then is used anyway: there is no start-up left to
race. An Outlook that had windows and has none is closing. It has the same 120 s to end, and is reported
after that, because no new Outlook opens before it has.

**Two clocks.** Windows says at what time Outlook started, and the record since when a connection is in its
step, both on the PC's clock. Set back by an hour, that clock made a running Outlook "0 s old" for an hour,
and no tool reached it. So each server also counts for how long it has seen this Outlook, this step and
this closing, on `MonotonicClock`, and the longer of the two holds (`OutlookSeenClock`).

The per-user record (`OutlookStartRecord`, `HKCU\Software\OutlookAI\OutlookStart`) holds the connection's
step and since when, which server started the running Outlook, and when it was first seen not responding
or with a window. Every OutlookAI process of the user reads it, so a server that did not start Outlook
can still say who did.

**The report (Q177 (a), Q178 (e)).** OutlookAI never ends Outlook. It says what is stuck and why, the
process ID, how to end it in Task Manager, and what that risks. For an Outlook with no window it says
that the user cannot see or close it and that starting Outlook does nothing until it is ended, never
that it clears by itself (`OutlookHangReport`, raised as `OutlookNotRespondingException`,
`OutlookUnresponsive` to the agent). `outlook_health` carries the same facts in `outlook.start`.

**The start log (Q178 (e)).** `%LOCALAPPDATA%\OutlookAI\outlook-start.log` has one line per step, wait,
verdict change and COM host kill. Keys are constants and values are reduced to tokens, so no sentence,
subject or store name can be written; a failure is its exception type and HRESULT, never its message.
At 1 MB it starts again and keeps one earlier file, `outlook-start.1.log`.

**A cancel stops the waiting, not the deadline (Q179 (b)).** The child serves one request at a time, so a
wedged one that nobody watched would hold up every later one. A cancelled request stays registered with
its deadline armed; an answer, the deadline or a lost host each clear it.

**A write is waited for, whoever has left.** A cancel stops the waiting of a request that only reads,
and of any request that was not sent yet, which then never is. Once a change is with Outlook, the server
waits for its answer or its deadline, though the app hears nothing of it: the draft is registered for
`discard_draft`, and a move keeps its audit line. Otherwise a draft whose app had given up would stand in
Drafts with no owner, and a repeat would make a second one.

**The rebuild only attaches (Q179 (c)).** After a disconnect the child re-runs a call once on a rebuilt
session, and only one that reads: `RPC_S_CALL_FAILED` is among the disconnects, and it means that the
call may already have run (`ComGateway.Run`). The rebuild attaches, or the caller is told of the
disconnect. Only the next request, through its own gate, starts Outlook (Q150 (a)).

## Without Outlook there is no search

A search compares the index with Outlook's own numbers before it answers (question 260), so
while Outlook cannot be asked - it hangs, its helper was replaced, an add-in update holds it -
`search` and `thread` **refuse**: an error of type `SearchRefused` with the reason
`outlookDoesNotAnswer` and what to do, which changes nothing and can be tried again. What to do
comes from the failure itself (`IOutlookAway`): its one next step for the user, or none where it
passes by itself. A start that failed is said with its
reason and with "Start Outlook, then ask again", until a new one is tried 20 seconds later; before
question 260 every call was told that Outlook was being started. When only the check of new mail
fails, the search refuses as well: for the mails that are missing where the numbers show them, and
else with `newMailNotRead`, because a draft that was changed or a mail that took the place of another
changes no number.

## Lifetime

Two independent guards end the child with its server, because an orphan that holds Outlook's COM is what
started all this: on 2026-08-15 one machine had **18 orphaned `OutlookAI.McpServer` processes**, one of
them wedged.

1. A Windows **Job Object** with `KILL_ON_JOB_CLOSE` (`ChildJobObject`). The kernel terminates the child
   when the parent's handle closes, including on a hard kill where no cleanup code runs.
2. The child watches the parent PID and exits if it disappears, covering the case where
   the job could not be created or the handle outlived the process.

### Orderly shutdown

Those guards end a child; they do not let it leave tidily. The child's Outlook references are released by
the `using ComGateway` in its own `Main`, which runs when it exits of its own accord and not when it is
terminated. So `Program` ends the server in a `finally` around `RunAsync`, in this order:

1. `RunningCalls.EndAsync` tells every call to stop and waits up to 10 s for a change that Outlook has,
   so that a draft or a move made just then has its line in the audit log. Requests that were still open
   have had their answer before this.
2. `ServerRuntime.ReleaseOutlookResources` disposes the gateway, and never makes one that no call had
   asked for. `ComHostSupervisor.Dispose` closes the pipe, gives the child its 2000 ms to release Outlook
   and leave, and then terminates it.

That covers stdin closing, which is how an MCP stdio server normally ends (the SDK calls
`StopApplication` on EOF, not `Environment.Exit`), Ctrl-C and SIGTERM, and an exception escaping the
host. It cannot cover `TerminateProcess`, a `FailFast` or an unhandled exception on a background thread.
There the job object ends the child, holding whatever it held.

**What that is worth, measured.** Not an unusable Outlook: Windows tears a dead client's references down.
On a test guest on 2026-09-15 a client was terminated while it held `Application`, `NameSpace` and a
`Folder`, and the next client had its folder in under half a second. On 2026-10-03, after the product's
own COM host was killed, the next server's `list_folders` answered in 1.0 s, and an Outlook with a window
open was gone within 0.3 s of File > Exit or `Application.Quit()`.

What does survive a kill is a hidden pin `Explorer`, and that keeps Outlook up (below). So the orderly
exit buys the session's leave of the session registry, with a `Close()` on the pin when it is the last
session out, and an `Unadvise` of the event sink, the one reference only we can retract.

### When a child has to let go of Outlook while the server goes on

Two cases, one act (`ComHostSupervisor.LetGoOfOutlook`): the child is ended in the background, with the
2000 ms of a shutdown to release Outlook, and the next request that needs Outlook starts another.

- **Another program told Outlook to quit** (`Application.Quit()`) while the child was connected. Outlook then
  does not end before the last program that uses it has let go, and its Quit event does not come (measured
  2026-07-23). The gate sees it closing and does it, at the first request that finds no other at work in the
  child; a server whose chat is idle lets go only at its next call. A person's close is not this case: the
  child hears the Quit event while no call runs, lets go by itself, and Outlook is gone in a second or two
  (`T2/LiveDisconnectRecoveryTests`; 11 of 11 runs of 26 and 28 December 2026).
- **A connection gave up on Outlook** (`OutlookNotRespondingException`). It holds objects that it cannot
  release, because a release is a call into the Outlook that does not answer. Ending the process does.

### When a child ends by itself

A crash is counted as a restart, stands in `outlook_health` with its exit code and the operation it was at,
and has a line in the start log (`host.ended`). The request that was with it gets that cause, and nothing
that failed before it. Whenever a child is gone, or says that Outlook is, the server also drops its lists of
mailboxes and folders (`IComGateway.OutlookGone`): the next Outlook can run with another profile.

### One pin, shared, closed by the last session out (Q118 (a), Q175 (b), Q208 B; 2026-11-18)

An Outlook without a window ends when its only compose window closes, a draft's hidden one included. A
hidden Explorer, the pin, keeps it up, and has to be closed again at the end. That is the job of a
**per-user session registry**: `%LOCALAPPDATA%\OutlookAI\outlook-sessions.txt`, changed only under the
named mutex `Local\OutlookAI.OutlookSessions` (`OutlookSessionRegistry`; its rules, pure and pinned by
`T1/OutlookSessionRegistryTests`, are `SessionRegistryRules`).

- **Every COM session joins it** when it connects - an OUTLOOK.EXE identified by its id and start time,
  the session by its process and a sequence number - and **leaves it** in `Dispose`. A session whose
  process is gone is pruned by the next change anyone makes. Who started an Outlook is not in it: the
  start record says that (`OutlookStartRecord.StarterOf`), and `outlook_health`'s start and sessions
  blocks both read that one note (227 (c)). The connection that starts Outlook writes the note under the
  start lock, before its settle wait.
- **No pin at connect** (Q175 (b)). The pin is made by the first compose that needs one
  (`EnsureComposeSurfacePin`, from new_draft, the reply and forward tools and update_draft), under the
  lock, only when Outlook has no Explorer, and **recorded by its window handle**. A recorded pin whose
  window still exists hidden in that Outlook stands for every session: sessions that draft at once make
  one.
- **The last session out closes it**, whoever made it and whoever started Outlook, and only while that
  window is hidden: a pin a person made visible (S6) is their window now, and is left alone. While
  another session is attached the pin stays, and a dead session's pin is adopted, never closed under the
  living.
- **A session that hears Outlook's Quit closes it** whatever else is attached, so the user's exit wins
  for every session.
- **The show-me path recognises a pin of any process** by its recorded window (`IsRecordedPin`), which
  the per-process `ComposeSurface.IsPin` could not (S6 below).
- **That Word is loaded is recorded per Outlook process** (Q208 B, question 223): the first draft in a
  window-less Outlook has Outlook load it with nothing shown (`ComposeSurface.LoadWordUnseen`), and every
  later draft, from any session, reads its editor directly. Only where that gives no editor does the draft
  activate its compose window, which then shows for a moment.
- **`outlook_health` lists the sessions** attached to the running Outlook, the pin and who made it,
  and what will end that Outlook - read from the file, never through Outlook.

What it does not cover: a pin whose every session was killed, with no OutlookAI session after it, stays
until the next session starts and later leaves - `outlook_health` names it as a problem, and File > Exit
ends Outlook meanwhile; and Outlook's own "Exit Now" on the tray icon with a pin present is unmeasured.
Both are accepted: neither costs mail, a hang or a wrong answer (decided 2026-12-28).

### Pins left behind, measured (Q118, 2026-10-03)

These are the numbers behind those rules, taken BEFORE the registry existed. A session then made its pin
at connect when it found no Explorer, and closed it only if it had started Outlook. Measured on
`OAI-UNINDEXED` (Office LTSC 2024 16.0.17932.20996) by `Testbed/guest/Measure-PinWindows.ps1`, which
drives real server processes over stdio with `list_folders` only and counts `Application.Explorers`
around every step. Raw logs: `Docs/research/q118-pin-measure/`.

| Outlook when the sessions connected | Pins made | Pins left after every session had ended |
| --- | --- | --- |
| the user's visible window | 0 - 11 sessions: 4 one at a time, 3 and 2 at once, 2 whose COM host was killed | 0 |
| not running; one session starts it | 1, the starter's | 0 - its normal exit closed it, and OUTLOOK.EXE left at once |
| not running; a second session attached 0.5 s after the starter's first call answered `OutlookStarting` | 2 - both found no Explorer | **1** - the starter closed its own; the second had not started Outlook and kept its |
| not running; the starter's COM host killed after it pinned | 1 | **1** |
| headless, started by a plain COM client with no pin; three sessions at once | 3 | **3** - none of them had started Outlook |

A pin that exists stops the next session from making one, so they multiply only in a race.

**What a pin left behind does:**

| | No pin left (control, and after the 11 sessions) | A pin left |
| --- | --- | --- |
| Outlook on its own | exits the moment the starter's pin closes | **stays up**, window-less, with nothing attached |
| `Application.Quit()`, no window open | - | **OUTLOOK.EXE still running 120 s later** (3 of 3) |
| the user opens Outlook | a normal window | a normal window, in the same process, beside the hidden pin |
| then File > Exit | exits in 0.3 s (2 of 2) | exits in 0.3 s (2 of 2) |
| then `Application.Quit()` | exits in 0-0.3 s (3 of 3) | exits in 0.3 s (1 of 1) |
| then the window's close button | exits in 0.2 s (1 of 1) | **OUTLOOK.EXE still running 120 s later**, invisible (2 of 2) |

Closing the hidden Explorers ended each such Outlook within 0.3 s (4 of 4).

**S6, measured.** With only hidden pins in an Outlook that had never shown a window, `ActiveExplorer()`
returned null. But once the user had opened a window over a pin and closed it, `ActiveExplorer()`
returned **the hidden pin** (2 of 2). The two calls `EnsureVisibleExplorer` makes on such an Explorer -
un-minimise, `Activate()` - made the pin's window visible (1 of 1), and the user's close of it then ended
OUTLOOK.EXE in 0.5 s.

**One session ending another's Outlook.** With A the starter and B attached, A's normal exit closed A's
pin and OUTLOOK.EXE left at once, under B, whose next call had to start a new one.

## Error contract

A failure sets MCP `isError: true` and carries a machine-readable body (`OutlookTools.Error`).

One trap, worth stating because it is invisible: the SDK rethrows `OperationCanceledException` only when
the **request** token fired. A server-side cancellation is a different token, so it would fall through to
the SDK's generic handler, and the client would receive the message-redacted
`"An error occurred invoking 'search'."`, next to the silence this design exists to remove.
`GuardAsync` therefore catches `OperationCanceledException` itself and tells the client's cancel from any
other.

### Crossing the boundary without losing the error

An exception cannot propagate across a process. The child renders it as four fields -
type name, message, HRESULT, refusal reason - and the parent rebuilds the closest
equivalent from `ComHostErrorMapper`'s type switch. Every one of those four is read off
whatever exception `ComHostServer.FromException` is handed, which makes that one function
the last place a wrapper can be caught.

And there are wrappers: two reflective hops sit in series (`ComHostServer.Invoke`, then
`GatewayRoutingProxy.Invoke`), and each wraps what its target throws in a `TargetInvocationException`. One
that gets through is silent. Every deliberate message reaches the agent as "Exception has been thrown by
the target of an invocation.", and `ComGateway`'s disconnect rebuild, which looks at the type, never
fires. Three things prevent that, independent on purpose:

- **The routing proxy unwraps its own hop** with `ExceptionDispatchInfo`, so the gateway's
  exception filter - which sits between the two hops and can therefore never be helped by
  anything the server does - sees the real failure.
- **The server's peel is a loop**, so a reflective layer added anywhere below cannot
  re-flatten everything silently.
- **T1 `ComHostErrorFidelityTests` audits the OUTCOME**, per operation, enumerated from
  `IOutlookSession` by reflection so a method added later is covered the day it is added.
  It runs the whole child side for real over an in-process pipe.

Both channels are audited, because most of this contract does not throw at all: it returns
null and sets `out string? error`, and the service layer branches on that string (a
cross-store retry runs only for `ItemNotFound`). That token travels as a by-ref output
inside a **successful** frame, so the exception path says nothing about it, and losing it
would change behaviour with no error anywhere to notice.

`check-pinned-constants.ps1` #10 covers the half a test cannot: the mapper's `case` list is
a second copy of "types the COM layer raises", spread across every `throw new` under
`Core/Com`, `Core/Text` and `ComHost/Host`, and no compilation can relate the two. A type
the switch does not name is not lost but demoted - it arrives as `ComHostRemoteException`,
whose `RemoteType` the tool layer reports as the error type so the agent still reads the
child's own word for the failure rather than the name of the pipe it crossed.

**A response too large to frame is refused, not fatal.** `EncodeFrame` refuses a payload over
`MaxFrameBytes` (64 MB). The serve loop answers that with a `ComHostResponseTooLargeException` frame that
names the operation, the size and the limit, and keeps serving; left to escape, it would end the child
and every later request with it. `OutlookTools.GuardAsync` turns it into a `ResponseTooLarge` error: ask
a read for less, and after a change, which did run, look before repeating it. T1 reaches it by injecting
a lower ceiling into `ComHostServer`.

**How big frames get is measured.** `ComHostFrameMeter` keeps the largest payload seen, in both
directions, and a count of refusals; `outlook_health` reports them beside the limit as
`comHost.largestFrameBytes`, `frameLimitBytes` and `framesRefusedTooLarge`. They are per SERVER process
and survive child restarts on purpose, because the question ("is 64 MB the right number?") is about the
product. The largest measured is 10,734,599 bytes, from one store of 20,000 mails outside the index.

A sweep's mail text is bounded where it is read (`OutlookComSession.SweepBodyCharsCap` and
`SweepBodyBytesBudget`; `Docs/magic-numbers.md` has the sizes). `read` can return about 0.5 MB, and what
the child reads for it is not bounded, on purpose: it counts `bodyTotalChars` over the whole body and
`body_offset` pages through it, so a cut in the child would make the total wrong and the end
unreachable. One mail too big for a frame gets the refusal above.

## What this does not fix

It does not make Outlook responsive. If Outlook is wedged, fresh mail is still unreachable. What changes
is that the failure is **fast, structured, per-request and recoverable**.
