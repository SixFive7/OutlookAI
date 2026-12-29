# The COM host: why the MCP server runs Outlook in a child process

## The incident this exists to prevent

On 2026-08-15 two `search` calls from a Claude Code session each hung for the full
1800-second client idle timeout and were aborted by the client. No error, no partial
result, no server-side timeout — silence.

Reproduced against the installed 3.0.1.321 build with a bounded stdio probe:

| call | result |
| --- | --- |
| `initialize` + `tools/list` | OK, 19 ms / 8 ms |
| `outlook_health` | **no response, 120 s** |
| `search` | **no response, 300 s** |
| `list_signatures` | **OK, 0.1 s** |

`list_signatures` answering normally is the important one: the process, the stdio
transport, JSON-RPC framing and MCP dispatch were all healthy. Only the tools that
touch the COM gateway were dead.

Managed stacks from two wedged processes — one caught wedged *in the wild*, mid-`search`:

```
# in-the-wild process, search
IDispatchInvoke  <-  ComposeSurface.TryPinProcess  <-  EnsureComposeSurfacePin  <-  Connect
    <- PumpedStaRunner.DrainWorkQueue <- PumpLoop

# probe process, outlook_health
RuntimeTypeHandle.AllocateComObject  <-  Activator.CreateInstance("Outlook.Application")
    <-  OutlookComSession.Connect
```

Both inside `OutlookComSession.Connect`, before any search logic ran — which is why
`outlook_health`, the natural diagnostic, hung identically.

The trigger was environmental: Outlook had stopped servicing COM. Verified independently
of this codebase — a plain PowerShell `New-Object -ComObject Outlook.Application` blocked
for over 60 s, with **no `#32770` dialog present** (so not a modal prompt) and Outlook's
UI thread failing `SendMessageTimeout(WM_NULL, SMTO_ABORTIFHUNG)` in 0–6 ms.

A control run against a healthy Outlook returned `outlook_health` in 1.0 s and `search`
in 6.2 s. So the hang is **conditional on Outlook's state** — but the defect is ours: we
turned a bad Outlook state into permanent, product-wide silence.

## The load-bearing constraint

**A blocked outbound COM call cannot be cancelled.** There is no timeout, no token, no
abort. Worse, the RCWs cannot be released either — `Marshal.ReleaseComObject` marshals
into the same wedged apartment and blocks in turn.

So an in-process timeout can only make the *caller* give up. The STA thread stays blocked
forever holding Outlook references. Every such timeout permanently leaks a thread and a
COM reference; after a few, the process is poisoned and must be recycled anyway.

**The only way to reclaim a wedged COM call is to end the process that made it.** That
single fact is the whole architecture.

## Shape

| Process | Owns | Can block on Outlook? |
| --- | --- | --- |
| `OutlookAI.McpServer.exe` (parent) | stdio/JSON-RPC, Windows Search index queries, result merging, supervision, signature tools | **Never** |
| `OutlookAI.ComHost.exe` (child) | the pumped STA thread, `Outlook.Application`, the pin Explorer, every late-bound call | Yes — and that is now safe |

The split follows a seam that already existed: the index tier queries Windows Search, not
Outlook, so the parent can compute index results with no COM at all.

Communication is a length-prefixed JSON frame over a named pipe. Length-prefixed rather
than newline-delimited because payloads carry mail bodies full of newlines, and a framing
desync would reproduce this very class of silent hang one layer down.

## Why the child has no internal timeouts

Deliberate. `PumpedStaRunner.Run` still blocks indefinitely on its work item, and that is
now correct: the child is not trying to survive a wedge, it is trying to *be disposable*
during one. Bounding the wait inside the child would recreate the leaked-thread problem
the process boundary exists to solve.

The bound lives in the parent, and its enforcement is `Process.Kill`.

## Supervision

`ComHostPolicy` holds the decisions as pure, total functions:

- `DecideDispatch` — dispatch / start-then-dispatch / refuse-backoff / refuse-unavailable
- `DecideInFlight` — keep-waiting / timeout-kill-child / fail-child-died / abandon-client-cancelled,
  where abandoning stops the waiting and never the deadline (Q179 (b), below); the deadline
  watchdog acts on it

They are pure so T1 can pin every branch with a synthetic clock, the same idiom
`SweepWalkBoundsTests` already uses for the sweep bounds. Otherwise the behaviour that
matters most would only be observable by wedging a real Outlook — neither reproducible
nor CI-safe.

Deadlines, by operation CLASS (`ComHostPolicy.DeadlineFor`, raised 2026-08-19): **300 s**
for an ordinary operation, **180 s** for connect (which may cold-start Outlook), **675 s**
for the check of recent mail and `thread`'s walk, and **5 s for the health probe** - the one budget deliberately left
short, because health must answer while Outlook is wedged and that is exactly when it is
asked. Exceeding the probe budget degrades the report rather than failing it.

**A request's deadline starts when it is sent, and one request is with the child at a time**
(2026-12-28). The others wait in the server for their turn. A tool's call waits as long as the longest
request there is may take (`ComHostPolicy.LongestWaitFor`), and that wait is not taken off the time it has
itself; a call whose caller set a limit waits no longer than that limit.
Until then every request was sent at once and its clock ran while it waited in the pipe, and at
a deadline the child is ended whatever it is doing: `outlook_health`'s 5 s probe, asked during a
longer call, could end a move or a draft in the middle. A request whose time is up before its
turn now gives up on its own wait (`OutlookBusyException`, `OutlookBusy` to the agent) and was
never sent; the request in front goes on. A request that only reads, for a caller with a limit, counts its
wait as part of it, so health's 5 s stay 5 s; it leaves when they are up, and what it asked ends by itself
or at its deadline. A request that changes something is waited for to the end once it is sent, and
always gets the whole deadline of its class then (`ComHostPolicy.DeadlineAfterQueue`): what its caller
had left after earlier steps is no reason to end a draft or a move half way. A child that hangs is still ended, at the deadline of the request that hangs
in it, and the next request gets a new child.

**None of these deadlines is how long an agent waits** (question 265 (a), 2026-12-28). A tool answers
within 45 s: with its result, or with a value that `wait_for_result` gives the result for, while the
work goes on here to its own deadline (`Tools/RunningCalls.cs`, `McpServer/README.md`). A Timeout is then
the result under that value. When the server ends with work under way, it lets the requests that are still
open have their answer, tells everything else to stop and waits up to 10 s for a change that Outlook has
(`RunningCalls.EndAsync`), so that a draft or a move made just then has its line in the audit log. Only
then does it close the pipe. An app that ends the server's process outright gets none of this.

The check of recent mail has a class of its own precisely so that giving it ten minutes does
not give every other tool ten minutes: its budget expiry is a documented partial answer
rather than an incident. Every other tool keeps a 300 s hang detector. The ordinary budgets are sized against measurement rather than habit - on a real
5-store profile a whole-store 7-day sweep is 36.6 s and a scan of an Inbox with its
subfolders, a mode since removed, 66.5 s, so the previous 120 s was under 2x the slowest HEALTHY operation observed,
which is a second work limit rather than a hang detector.

Failure of a request is not failure of the server: the child is killed, the caller gets a
structured `Timeout` error, and the next call spawns a fresh child. Repeated start
failures trigger a backoff so a broken machine does not become a spawn loop.

**Not every expiry is evidence of a wedge** (`ComHostPolicy.TimeoutIndicatesUnresponsiveness`,
2026-08-19). A caller that hands the gateway its own budget - the freshness sweep, the
thread walk, a move batch - is stating how much of ITS work it will pay for, and it always
has somewhere to degrade to. Reaching that budget says the work was big, not that the host
is deaf, so it no longer counts toward the two-strike breaker. Before this, two ordinary
slow searches on a large mailbox opened the breaker and every COM request then failed fast
for 30 s, with nothing wrong but the size of the mailbox. The unqualified class deadlines
still count, health included. The kill and the restart happen either way: nothing else can
reclaim a blocked COM call, and the child serves requests serially.

## The kill, and why it is not the contradiction it looks like

When a deadline expires the parent calls `Kill(entireProcessTree: true)` on the child. Read
beside `PumpedStaRunner.Dispose`, which refuses to abort its STA thread on the grounds that
"a COM call could be mid-flight", the two disciplines look opposed. They are not, and the
difference is which process survives. `Thread.Abort` injects an asynchronous exception into
a thread in a process that KEEPS RUNNING, leaving it holding half-released COM proxies, a
corrupted apartment and an unusable `Application` reference - a permanently broken child
that still answers the pipe. `TerminateProcess` destroys the whole address space at once,
and Windows tears down the LRPC endpoints and Outlook's references to the dead client with
it. The child's refusal protects the child's own remaining life; the kill ends that life,
so there is nothing left to protect.

**OUTLOOK.EXE is never in the killed tree**, established four ways in the 2026-08-18 audit:
there is exactly one `Process.Start` on this whole path and it starts the COM host; Outlook
is COM-ACTIVATED, so the SCM's service host is its parent, which this repo already measured
on a live wedge (`OUTLOOK.EXE -Embedding`, parent `svchost.exe`, below); job membership is
inherited only by processes a job member creates, and the child creates none; and
`entireProcessTree` walks recorded parentage. So this is a CLIENT death, not a server kill.
No store is left half-written by it.

What the kill does cost is caller certainty, and that is handled where the caller can act
on it rather than by a grace period:

- a request the child took down with it is told whether ITS operation is safe to repeat, from the
  same `ComSessionOperations` classification the disconnect-rebuild uses. Reads are told
  retrying is safe; anything that changes mail is told the outcome is UNKNOWN and to check
  first. It used to say "retry it" to all of them alike, which over a killed `TrySendDraft`
  is advice to send twice.
- a killed SEND reports that the mail may be sitting in the Outbox - the words the
  neighbouring `SendCallFailed` branch has always used - and writes a `send_outcome_unknown`
  audit line, so the trail records the gap instead of merely containing one. Since Q257 a
  `send` repeated with the same id reads that line and the draft's state, and answers
  `already_sent` for a mail that went out instead of sending it twice.
- an orderly teardown waits after closing the pipe before terminating, which makes the
  child's own EOF-exit path reachable. It costs nothing on the deadline path, where the
  process is already gone. A replacement waits `CleanExitGraceMilliseconds` (250 ms, with a
  caller blocked on it); shutdown waits `ShutdownExitGraceMilliseconds` (2000 ms, with
  nobody waiting) — see **Lifetime** for why shutdown is the only one that meets a child
  with a live Outlook session.

**A stop-request-and-grace protocol was considered and rejected.** `ComHostServer.ServeAsync`
calls `Invoke` synchronously inside its read loop, so while wedged the child is not reading
the pipe at all: a stop frame would sit unread until the wedged operation returned, which by
definition it never does. In the case the deadline exists for, a polite request is not merely
slow - it is structurally undeliverable.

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
against the ordinary 120 s when this was written). It is an *enhancement*: search already holds
its indexed answer before the sweep runs, and the tool's own description promises
"sub-second and cheap". Healthy sweeps measure 0.5–6 s.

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

Bounding calls, then remembering across them, still left every *first* encounter with an
unavailable Outlook paying real time. The cheapest fix turned out to need no COM at all.

Windows already tracks whether a window's owning thread is servicing its message queue,
and answers in microseconds through `IsHungAppWindow`. `OutlookLiveness` reads it and
classifies Outlook as **not running / starting / responsive / not responding**, before any
COM is attempted. Three things fall out of that one free check:

- **Hung** - refuse instantly. No child spawned, no budget spent, no kill needed.
- **Starting** - warm Outlook up in the background, and wait for it at this gate, before a
  child has the call: a look every half second, so a start that hangs or fails ends the wait
  with its reason. `outlook_health` does not wait; it says that Outlook is starting. Until
  2026-12-28 every tool said so, with a number of seconds to come back after.
- **Not running** - start Outlook at most once per 20 s cooldown. This is the **anti-churn
  guard**, and it exists because of the root cause below.

Measured against the same wedged Outlook, first call, no warm-up:

| tool | originally | per-call bounds | + breaker | + liveness |
| --- | --- | --- | --- | --- |
| `outlook_health` | 126 s | 5.8 s | 5.8 s | **0.6 s** |
| `search` | 120 s | 120 s | 30 s | **0.2 s** |
| `list_accounts` | 120 s | 120 s | 120 s | **0.04 s** |

Over 70 sequential and 12 concurrent calls against that wedge, **no COM host was spawned
at all** and Outlook was never restarted.

## Root cause: we were wedging Outlook ourselves

Analysis of a live wedge on 2026-08-16 found the process was `OUTLOOK.EXE -Embedding`
with parent `svchost.exe` - i.e. **COM-activated by us**, not launched by the user. It had
burned 1.34 s of CPU, made no network calls at all, and stopped immediately after loading
add-ins; the event log showed **two Outlook starts 39 seconds apart**, the second never
completing startup.

The suspected mechanism is our own doing: a timeout kills the COM host, that host was the
last COM client of an Outlook *we* had started headlessly, so Outlook begins shutting down
- and the very next request activates it again while the previous instance is still
exiting. Starting Outlook on top of an exiting one is a well-known way to get a
half-initialised, wedged process.

Hence the cooldown. The breaker helps here too, by removing the rapid kill/respawn cycle
that produced the churn. This is inference from strong evidence, not proof: confirming it
needs a native stack, and no debugger is installed on that machine.

## Starting Outlook without racing its add-ins (2026-11-18)

**The hang of 2026-11-15.** A server cold-started `OUTLOOK.EXE -Embedding` through COM to answer
`list_accounts`, and within its first second asked for the namespace, logged on, made the pin
(which opens the default Inbox) and read every store. In a COM start Outlook loads its add-ins at
once and opens stores only when asked. While Outlook was opening an Exchange store for that call -
holding a lock, inside a cross-process call of its own - the Teams Meeting add-in called back into
it from a thread-pool thread, and Outlook's main thread deadlocked on itself. Its every window was
hidden: the user could not see it, could not close it, and every start of Outlook was handed to it.
The installed server was 3.1.0.325, with none of this document's machinery; master would have
answered at once, but would have prevented nothing and told the user "restarting Outlook fixes it
now", which for an Outlook with no window is not true. The decisions that followed, all by the
maintainer on 2026-11-18, are what this section describes.

**Settle before a mailbox is opened (Q175 (a)).** A connection opens nothing in an Outlook until
it has settled: at least `OutlookStartPolicy.MinimumAgeMilliseconds` (20 s) old, the add-in's
start-up stamp present, and its main thread idle. The stamp is the add-in's own
(`HKCU\Software\OutlookAI\AddIn`: the process id, then the time, written last in
`ThisAddIn_Startup`); an add-in from before it is recognised by its tuning reconcile's time, and an
add-in not set to load is not waited for. Idle is measured, not assumed: the main thread - the
owner of Outlook's hidden `mspim_wnd32` window - must use under a tenth of a 500 ms sample and
answer `WM_NULL` within a second. The wait runs on the connection's STA thread and keeps its
messages flowing (`PumpedStaRunner.PumpedWait`). When Outlook was not running the wait comes after
`CreateInstance`, which starts it and opens nothing; when it was running it comes BEFORE, because
`CreateInstance` against a hung Outlook blocks with no limit (the 2026-08-15 probe stack above).
The wait narrows the race; it cannot close it, because another add-in's own calls are outside
OutlookAI's reach.

**One connection at a time (Q175 (e)).** Every Claude Code session runs its own server, and eight
were running that day. A connection takes `OutlookStartLock` - a mutex in the session's namespace -
from before it looks whether Outlook runs until it is connected, so of several servers asking a
closed Outlook at once one starts it and the others wait, then attach. A holder that dies leaves
the mutex abandoned, and the next connection says so in the start log.

**A limit on "starting", and a record (Q176 (c)).** "Starting" used to have no end: an Outlook that
hung before creating its windows read as starting for ever, and the agent was told nothing was
wrong. Past `OutlookStartPolicy.StartingLimitMilliseconds` (120 s) an Outlook still without windows
is reported as not responding, and so is a connection that has waited that long in one start-up
step. An Outlook that responds but has not met every settle condition by then - its add-in
disabled, say - is used anyway: there is no start-up left to race. An Outlook that had windows and
has none is closing, not stuck. The per-user record (`HKCU\Software\OutlookAI\OutlookStart`)
holds the connection's step and since when, which server started the running Outlook, and when it
was first seen not responding or with a window; every OutlookAI process of the user reads it, so a
server that did not start Outlook can still say who did.

**The gate in front of each request.** `ComHostSupervisor` asks `OutlookStartPolicy` instead of the
bare liveness verdict: an Outlook that is settling - young, its stamp missing, another connection
in progress - gets a warm-up, and the call waits (`InvokeWhenReadyAsync`); one stuck past the limit
is refused with the report below; one that could not be started is refused with what went wrong, and
the next start waits out the cooldown. The test override `OUTLOOKAI_COMHOST_LIVENESS` keeps the bare
verdict, as the supervision tests need.

**The report (Q177 (a), Q178 (e)).** OutlookAI never ends Outlook. It says what is stuck and why,
the process ID, how to end it in Task Manager, and what that risks - unsaved text in a compose
window, mail waiting in the Outbox, a data file checked at the next start - and for an Outlook with
no window it says the user cannot see or close it and that starting Outlook does nothing until it
is ended, never that it clears by itself (`OutlookHangReport`, raised as
`OutlookNotRespondingException`, `OutlookUnresponsive` to the agent). `outlook_health` carries the
same facts in `outlook.start`.

**The start log (Q178 (e)).** `%LOCALAPPDATA%\OutlookAI\outlook-start.log`: one line per step, wait,
verdict change and COM host kill, keys constant and values reduced to tokens, so no sentence,
subject or store name can be written - failures by exception type and HRESULT, never by message.
Appended through the audit log's own append handle, about 1 MB kept.

**A cancel stops the waiting, not the deadline (Q179 (b)).** The supervisor's description has
always said the watchdog runs whoever is awaiting the result, and its cancel path disarmed it. A
cancelled request now stays registered with its deadline armed; an answer, the deadline or a lost
host each clear it. `ComHostPolicy.DecideInFlight` says so and the watchdog acts on it, so it is no
longer a decision nothing calls.

**A write is waited for, whoever has left (2026-12-28).** The cancel stops the waiting of a request
that only reads, and of any request that was not sent yet, which then never is. Once a request that
changes something is with Outlook, the server waits for its answer or its deadline: the draft it makes
is registered for `discard_draft` and written to the audit log, and a move keeps its audit line. The
app hears nothing of it, as the protocol wants. Until then a draft whose app had given up stood in
Drafts, `discard_draft` refused it, and a repeat made a second one.

**The rebuild only attaches (Q179 (c)).** The child's one-shot rebuild of a read after a
disconnect used to reconnect with starting allowed. On 2026-11-15 it started Outlook 67 ms after
the hung one was ended, for a client that had left twelve minutes before. It now attaches or reports
the disconnect; only the next request, through its own gate, starts Outlook (Q150 (a)). Q212 (a)'s
folder searches of an Exchange mailbox with Outlook closed start it through the same
`OutlookComSession.Connect`, so everything above applies to them too.

## Degraded results are stated, not implied

When the live check cannot run, `search` still **succeeds** and returns its indexed answer
- discarding results we already hold would be the worse failure, and `isError` would
invite clients to throw them away. It carries `degraded: true` and
`freshness: "index-only"` alongside prose opening with `INCOMPLETE RESULTS - TELL THE
USER`. `degraded: true` means "not fully fresh" and now has two shapes: the sweep did not
run at all (`freshness: "index-only"`, above), or it ran and covered only part of its
scope (`freshness: "partial"`, with `sweep.coverageGaps` naming which
coverage holes fired - failed folders, the per-folder item cap, the time budget, skipped
folders and the rest of `FreshMerge.DescribeCoverageGaps`). Read the
flag, not either value: a partial sweep used to report `freshness: "live"` with no
degradation, so a caller reading fields rather than prose was told a partial answer was
complete. A result that looks complete and quietly is not is the one failure mode here that
misleads a reader rather than merely inconveniencing them.

## Lifetime

Two independent guards, because the failure they prevent — an orphaned process holding
Outlook COM — is the one that started all this. On 2026-08-15 this machine had **18
orphaned `OutlookAI.McpServer` processes**, one of them wedged.

1. A Windows **Job Object** with `KILL_ON_JOB_CLOSE`. The kernel terminates the child when
   the parent's handle closes, including on a hard kill where no cleanup code runs.
2. The child watches the parent PID and exits if it disappears, covering the case where
   the job could not be created or the handle outlived the process.

### Orderly shutdown

Both guards above are about the child not OUTLIVING the server. Neither is about the child
leaving tidily, and until this was added nothing was: the child's Outlook references are
released by the `using ComGateway` in its own `Main`, which runs when it exits of its own
accord and not when it is terminated. `CleanExitGraceMilliseconds` existed for exactly that
and had **no production caller holding a session** — the only teardown that meets one is
`ComHostSupervisor.Dispose`, reached only from `RemoteComGateway.Dispose`, and the shipped
server never disposed its gateway (a `static Lazy` in `ServerRuntime`, not a DI singleton,
so the host container never disposed it either). Every exit was the terminate path while the
code read as though one of them was not.

`Program` now releases in a `finally` around `RunAsync`. That covers stdin closing (how an
MCP stdio server normally ends — the SDK calls `StopApplication` on EOF rather than
`Environment.Exit`, checked against the shipped 2.2.0 assembly), Ctrl-C/SIGTERM via the
default `ConsoleLifetime`, and an exception escaping the host. It cannot cover
`TerminateProcess`, a `FailFast`, or an unhandled background-thread exception; on those the
job object still ends the child, holding whatever it held.

**What that is worth, measured.** Not an unusable Outlook. On 2026-09-15, on the test guest
from a cold boot, a client terminated with `TerminateProcess` while holding `Application`,
`NameSpace` and a `Folder` left the next client's `CreateObject` / `GetNamespace` /
`GetDefaultFolder` at 0.37 / 0.02 / 0.05 s, and repeating it with an unclosed pin `Explorer`
changed nothing. Windows does tear a dead client's references down. What the same run showed
surviving is the **pin `Explorer` itself** (`explorers=1` against the live Outlook
afterwards). What a pin left behind costs, and when one is left at all, was measured with the
product on 2026-10-03 - next section. So the orderly exit buys the session's leave of the session
registry - and with it a `Close()` on the pin when it is the last session out (next section) - and an
`Unadvise` of the event sink — the one reference only we can retract. What a killed COM host's sink leaves
behind was seen on 2026-10-03, when the pin measurement below killed the product's own COM host: the next
server's `list_folders` answered in 1.0 s and two at once in 1.5 s, as fast as in sessions with no kill
before them, and with a window open Outlook was gone within 0.3 s of File > Exit or `Application.Quit()`.
What does keep Outlook up after a kill is the hidden pin, as the table below shows, and it does so without a
kill as well (`Docs/research/q118-pin-measure`).

### One pin, shared, closed by the last session out (Q118 (a), Q175 (b), Q208 B; 2026-11-18)

What the measurement below found left behind is now prevented by a **per-user session registry**:
`%LOCALAPPDATA%\OutlookAI\outlook-sessions.txt`, read and rewritten only under the named mutex
`Local\OutlookAI.OutlookSessions` (`OutlookSessionRegistry`; its rules, pure and pinned by
`T1/OutlookSessionRegistryTests`, are `SessionRegistryRules`).

- **Every COM session joins it** when it connects - an OUTLOOK.EXE identified by its id and start time,
  the session by its process and a sequence number - and **leaves it** in `Dispose`. A session whose
  process is gone is pruned by the next change anyone makes. Who started an Outlook is not in it: the
  start record says that (`OutlookStartRecord.StarterOf`), and `outlook_health`'s start and sessions
  blocks both read that one note (227 (c), decided 2026-11-30). The connection that starts Outlook
  writes it under the start lock once `Outlook.Application` has been created and the new OUTLOOK.EXE
  is seen, before its settle wait, with its server's process and its own.
- **No pin at connect** (Q175 (b)). The pin is made by the first compose that needs one
  (`EnsureComposeSurfacePin`, from new_draft, the reply and forward tools and update_draft), under the
  lock, only when Outlook has no Explorer, and **recorded by its window handle**. A recorded pin whose
  window still exists hidden in that Outlook stands for every session: sessions that draft at once make
  one.
- **The last session out closes it**, whoever made it and whoever started Outlook - through its own
  reference, or found among `Application.Explorers` by its window - and only while that window is
  hidden: a pin a person made visible (S6) is their window now, and is left alone. While another session
  is attached the pin stays: a dead session's pin is adopted, never closed under the living, and a
  session that started Outlook no longer ends it under the others when it leaves first.
- **A session that hears Outlook's Quit closes it** whatever else is attached, so the user's exit wins
  for every session.
- **The show-me path recognises a pin of any process** by its recorded window (`IsRecordedPin`), which
  the per-process `ComposeSurface.IsPin` could not (S6 below).
- **That Word is loaded is recorded per Outlook process** (Q208 B, question 223): the first draft in a
  window-less Outlook has Outlook load it with nothing shown (`ComposeSurface.LoadWordUnseen`), and every
  later draft, from any session, reads its editor directly. Only where that gives no editor does the draft
  activate its compose window, which then shows for a moment.
- **`outlook_health` lists the sessions** attached to the running Outlook, the pin and who made it,
  whether OutlookAI started Outlook, and what will end it - read from the file, never through Outlook.

What it does not cover: a pin whose every session was killed, with no OutlookAI session after it, stays
until the next session starts and later leaves - `outlook_health` names it as a problem, and File > Exit
ends Outlook meanwhile; and Outlook's own "Exit Now" on the tray icon with a pin present is still
unmeasured. Both are accepted: neither costs mail, a hang or a wrong answer (decided 2026-12-28). A new
server's first call does wait for an Outlook that is on its way out instead of starting another: an Outlook
that had finished starting and shows no window any more is answered as closing, with a time to come back
(`OutlookStartPolicy.Decide`, 2026-11-18).

### Pins left behind, measured (Q118, 2026-10-03)

Measured on `OAI-UNINDEXED` (Office LTSC 2024 16.0.17932.20996; the staged server at `fd2c58b`,
whose pin code is unchanged since) by `Testbed/guest/Measure-PinWindows.ps1`, which drives real
server processes - each with its own COM host - over stdio with `list_folders` only, and counts
`Application.Explorers` with each one's window (`IOleWindow`, `IsWindowVisible`) around every step.
Raw logs: `Docs/research/q118-pin-measure/` (until 2026-11-17 only in the scratch folder of the
worktree that ran it).

**Where a pin is made.** Only by a session that finds NO Explorer (`ComposeSurface.TryPinProcess`'s
count guard) - not by every session, as an earlier reading of `Connect` had it:

| Outlook when the sessions connected | Pins made | Pins left after every session had ended |
| --- | --- | --- |
| the user's visible window | 0 - 11 sessions: 4 one at a time, 3 and 2 at once, 2 whose COM host was killed | 0 |
| not running; one session starts it | 1, the starter's | 0 - its normal exit closed it, and OUTLOOK.EXE left at once |
| not running; a second session attached 0.5 s after the starter's first call answered `OutlookStarting` | 2 - both found no Explorer | **1** - the starter closed its own; the second had not started Outlook and kept its |
| not running; the starter's COM host killed after it pinned | 1 | **1** |
| headless, started by a plain COM client with no pin; three sessions at once | 3 | **3** - none of them had started Outlook |

A pin that exists stops the next session from making one, so pins do not pile up over sessions one
after another - the later sessions, one at a time and at once (five in the race row, three in the
killed row, one in the last), added none. They multiply only in a race: sessions that connect while
Outlook has no Explorer yet.

**What a pin left behind does.** No Outlook here was killed: each one a pin kept up was ended in the
end by closing its hidden Explorers (4 times, each within 0.3 s) or, once, by the user's close of the
pin the show-me path had made visible (S6 below).

| | No pin left (control, and after the 11 sessions) | A pin left |
| --- | --- | --- |
| Outlook on its own | exits the moment the starter's pin closes | **stays up**, window-less, with nothing attached |
| `Application.Quit()`, no window open | - | **OUTLOOK.EXE still running 120 s later** (3 of 3) |
| the user opens Outlook | a normal window | a normal window, in the same process, beside the hidden pin |
| then File > Exit | exits in 0.3 s (2 of 2) | exits in 0.3 s (2 of 2) |
| then `Application.Quit()` | exits in 0-0.3 s (3 of 3) | exits in 0.3 s (1 of 1) |
| then the window's close button | exits in 0.2 s (1 of 1) | **OUTLOOK.EXE still running 120 s later**, invisible (2 of 2) |

**S6, measured.** `ActiveExplorer()` returned null whenever only hidden pins were there in an Outlook
that had never shown a window (every such reading, with 1, 2 or 3 pins), and the user's window
whenever one was open. But once the user had opened a window over a pin left behind and closed it,
`ActiveExplorer()` returned **the hidden pin** (2 of 2). The two calls `EnsureVisibleExplorer` makes
on such an Explorer - un-minimise, `Activate()` - made the pin's window visible (1 of 1), and the
user's close of it then ended OUTLOOK.EXE in 0.5 s. `ComposeSurface.IsPin` cannot stop that: its
registry is per process, and each server is its own process.

**One session ending another's Outlook.** With A the starter and B attached, A's normal exit closed
A's pin and OUTLOOK.EXE left at once, under B; B's next call answered `OutlookStarting` in 10 ms and
went through 3.1 s later against a new OUTLOOK.EXE that B had started and pinned.

## Error contract

Failures now set MCP `isError: true` and carry a machine-readable body, rather than the
previous convention of a protocol-level *success* whose text happened to contain an
`error` object.

One trap, worth stating because it is invisible and would silently reintroduce the
original symptom: the SDK rethrows `OperationCanceledException` only when the **request**
token fired. A server-side deadline is a different token, so it falls through to the
SDK's generic handler and the client receives the message-redacted
`"An error occurred invoking 'search'."` — silence-adjacent, which is exactly what this
work exists to eliminate. `GuardAsync` therefore catches `OperationCanceledException`
itself and distinguishes deadline expiry from client cancellation explicitly.

### Crossing the boundary without losing the error

An exception cannot propagate across a process. The child renders it as four fields -
type name, message, HRESULT, refusal reason - and the parent rebuilds the closest
equivalent from `ComHostErrorMapper`'s type switch. Every one of those four is read off
whatever exception `ComHostServer.FromException` is handed, which makes that one function
the last place a wrapper can be caught.

It was not caught there for the whole of the process split's first life. Two reflective
hops sit in series (`GatewayRoutingProxy.Invoke` → `ComHostServer.Invoke`), so a session
failure arrived wrapped twice and the server peeled one layer; what went on the wire was
the inner wrapper - `TargetInvocationException`, "Exception has been thrown by the target
of an invocation.", no HRESULT, no reason. Nothing failed. The whole type switch was
unreachable, `ComGateway`'s disconnect rebuild had never once fired in this process, and
every deliberate message the session takes trouble to write reached the agent as that one
sentence. It was found on 2026-08-18 by a probe that happened to name a folder that does
not exist.

Three things keep it fixed, and they are deliberately independent:

- **The routing proxy unwraps its own hop** with `ExceptionDispatchInfo`, so the gateway's
  exception filter - which sits between the two hops and can therefore never be helped by
  anything the server does - sees the real failure.
- **The server's peel is a loop**, so a reflective layer added anywhere below cannot
  re-flatten everything silently.
- **T1 `ComHostErrorFidelityTests` audits the OUTCOME**, per operation, enumerated from
  `IOutlookSession` by reflection so a method added later is covered the day it is added.
  It runs the whole child side for real over an in-process pipe. Note what that implies:
  it fails only when the boundary actually loses something, so removing either unwrap
  alone leaves it green - which is the point of having two.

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

**A response too large to frame is refused, not fatal.** `EncodeFrame` rejects a payload
over `MaxFrameBytes` (64 MB), and that refusal used to be thrown from a write the serve
loop guarded with `catch (IOException)` only: it left the loop, `Main` printed it to stderr
and the child exited. The caller was told the COM host had gone away - the one fact that
says nothing about what to do next - and every later request died with the host too,
including the ones that would have fitted. The loop now answers with a
`ComHostResponseTooLargeException` frame naming the operation, the size and the limit, and
keeps serving; `OutlookTools.GuardAsync` turns it into a `ResponseTooLarge` error whose
advice is to narrow the request rather than retry it. Reached in T1 by injecting a lower
ceiling into `ComHostServer` - the same branch and the same serve loop, without a 64 MB
allocation in a tier that runs in two minutes.

**How big frames actually get is now measured.** `ComHostFrameMeter` keeps a high-water
mark of the largest payload seen, in both directions, and a count of refusals;
`outlook_health` reports them beside the limit as `comHost.largestFrameBytes`,
`frameLimitBytes` and `framesRefusedTooLarge`. The mark is per SERVER process and
deliberately survives child restarts - the child is restartable and its own counters die
with it, while the question ("is 64 MB the right number?") is about the product. Reading it
matters because ordinary use could come near the limit until mail text was bounded where it
is read (2026-08-18: `OutlookComSession.SweepBodyCharsCap` and `SweepBodyBytesBudget`;
`Docs/magic-numbers.md` has the sizes). The largest measured is 10,734,599 bytes, from one store
of 20,000 mails outside the index. `read` is not bounded there on purpose: it counts
`bodyTotalChars` over the whole body and `body_offset` pages through it, so a cut in the helper
would make the total wrong and the end unreachable. One mail too big for a frame gets the refusal
above.

## What this does not fix

It does not make Outlook responsive. If Outlook is wedged, fresh mail is still
unreachable. What changes is that the failure is **fast, structured, per-request and
recoverable**, and that index results — already computed before the sweep, and previously
thrown away by the hang — are returned with a `coverage` block saying what was and was not
covered.
