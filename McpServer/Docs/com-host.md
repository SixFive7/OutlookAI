# The COM host: why the MCP server runs Outlook in a child process

## What goes wrong without it

Outlook can stop serving COM with no dialog on screen. Any program that then asks for `Outlook.Application` waits
without an answer: a plain PowerShell `New-Object -ComObject` blocked for over 60 s. When the server itself makes such
a call, its tools hang until the app gives up on them, with no error and no partial result, and `outlook_health`, the
tool that should say why, can hang behind the same call.

## The load-bearing constraint

**A blocked outbound COM call cannot be cancelled.** It has no timeout, no token and no abort. Its references cannot
be released either: `Marshal.ReleaseComObject` calls into the same apartment that does not answer, and blocks in turn.
A timeout inside the process only makes the *caller* give up, while the STA thread stays blocked for good.

**The only way to reclaim such a call is to end the process that made it.** The whole design follows from that.

## Shape

| Process | Owns | Can block on Outlook? |
| --- | --- | --- |
| `OutlookAI.McpServer.exe` (parent) | stdio and JSON-RPC, the Windows Search queries, the merging of results, supervision, the signature tools | **Never** |
| `OutlookAI.ComHost.exe` (child) | the pumped STA thread, `Outlook.Application`, the hidden Explorer that keeps Outlook up, every late-bound call | Yes, and here that is safe |

**The contract is `IOutlookSession`.** The parent holds it as `RemoteSessionProxy`; the child calls it by reflection,
through its `ComGateway` (`ComHostServer.Run`). So a method added to the interface works on both sides at once. It
still needs its place in `ComSessionOperations` - does it only read, or does it change something - which T1 demands,
and one in `ComOperationClasses` when its deadline is not the ordinary one.

**The pipe** is a named pipe that the parent makes for one child, and both ends refuse anyone but the same user. A
frame is a 4-byte length and then UTF-8 JSON (`ComHostProtocol`): a request, its response, or one of two events,
`ready` and `outlookGone`.

**The start.** The child is started by the first request that gets past the gate, or by the gate's own warm-up
(**Asking Windows first**). It finds the pipe's name and the parent's process id in its environment. Connecting to the
pipe and saying `ready` share one budget of at most 30 s (`ComHostPolicy.HandshakeBudgetFor`). It connects to Outlook
at its first operation, not before.

**The child has no limit on a call, on purpose.** `PumpedStaRunner.Run` waits for its work item without one. The child
does not try to survive a hang, it tries to *be disposable* during one, and a bound in there would bring back the
leaked thread. What it does bound is the waiting between its calls, as for Outlook to settle or for the start lock.
The bound on a call lives in the parent, and its enforcement is `Process.Kill`.

## Supervision

The decisions are pure functions, so that T1 pins every branch without a real Outlook that hangs:
`OutlookStartPolicy.Decide` says how Outlook stands (**Asking Windows first**), and `ComHostPolicy` holds the deadlines,
what each request may wait for and when the breaker opens (`DecideBreaker`, **The breaker**).

The deadlines go by operation class (`ComOperationClasses.ClassOf`, `ComHostPolicy.DeadlineFor`). Their values and the
measurements behind them stand in `ComOperationBudgets`:

| Class | Deadline | What runs under it |
| --- | --- | --- |
| `Operation` | 300 s | every operation not named below |
| `Connect` | 180 s | the supervisor's own question, `GetProfileName`: the warm-up, which may start Outlook, and the breaker's |
| `FreshnessSweep` | 675 s | the check of recent mail and `thread`'s walk; both hand in a budget of 600 s, and that one ends them |

Each question of `outlook_health` has 5 s (`HealthProbeDeadlineMs`). Short on purpose: it is asked when Outlook hangs.
Running out degrades its report and never fails it. Only its counts of the mail per folder have more, up to 13 s: they
stop by themselves after 8 s, and the 5 s of any other question come on top of that. A child that has not answered
anything yet may still be connecting, and a request of 5 s would end it. So such a question waits for the supervisor's
own first (`InvokeAsync`, `asksHowThingsAre`), which goes on when the caller leaves; the next one waits for that same
question. All of it is on the caller's one limit.

The check of recent mail has a class of its own so that its ten minutes are not every other tool's. It stops itself 15
s before its budget is up (`MailService.SweepWorkBudgetMs`), at a store or folder boundary, and returns what it
covered. The 300 s are a hang detector and no work limit: the slowest healthy operation measured took 66.5 s. Several
calls inside one `IComGateway.Run` share its 300 s, or the caller's own budget; a wait for Outlook or for a turn is
not counted (`ComHostRequestContext`).

**One request is with the child at a time, and its deadline starts when it is sent.** With several in the pipe,
`outlook_health`'s 5 s, asked during a longer call, could end a move or a draft in the middle, because at a deadline
the child is ended whatever it is doing. So the others wait in the server for their turn, a tool's call as long as the
longest request there is may take (`ComHostPolicy.LongestWaitFor`), and that wait is not taken off its own time. A
request whose wait is up before its turn was never sent (`OutlookBusyException`, `OutlookBusy` to the agent). The same
answer goes to one that had its turn so late that its own limit passed first: an earlier request took all or part of
that time. Two kinds of request differ:

- **One that only reads, for a caller with a limit,** counts its wait as part of that limit, so health's 5 s stay 5 s.
  Its caller leaves when they are up; what it asked ends by itself or at its deadline.
- **One that changes something** always gets the whole deadline of its class once it is sent
  (`ComHostPolicy.DeadlineAfterQueue`). What its caller had left after earlier steps is no reason to end a draft or a
  move half way.

**A cancel stops the waiting, not the deadline.** A cancelled request stays registered with its deadline armed,
because a hung one that nobody watched would hold up every later one. A request that was not sent yet never is. A
change that Outlook already has is waited for to its answer or its deadline, whoever has left: otherwise a draft whose
app had given up would stand in Drafts with no owner, and a repeat would make a second one.

**None of these deadlines is how long an agent waits.** A tool answers within 45 s, with its result or with a value
that `wait_for_result` gives the result for (`Tools/RunningCalls.cs`). A Timeout is then the result under that value.

**A request ends once**: by its answer, at its deadline or with its child (`PendingRequest.TryEnd`). So an answer that
came in time is never followed by the end of the child that gave it.

**A request that fails does not fail the server.** At a deadline the child is killed, the caller gets a structured
`Timeout` error, and the next call starts a new child. After three starts in a row that failed, no child is started
for 30 s (`StartFailureBackoffThreshold`, `StartBackoffMilliseconds`).

**After a disconnect** the child runs a call once more on a rebuilt session, and only one that reads:
`RPC_S_CALL_FAILED` is among the disconnects, and it means that the call may already have run (`ComGateway.Run`). The
rebuild attaches and never starts Outlook: only the next request does, through its own gate. So a user who closes
Outlook does not see it come back for a call that was still running.

## The kill

At a deadline the parent calls `Kill(entireProcessTree: true)` on the child. In that same child
`PumpedStaRunner.Dispose` refuses to abort its STA thread, because a COM call could be mid-flight. Both are right.
`Thread.Abort` leaves a broken child with half-released COM proxies that still answers the pipe. `TerminateProcess`
takes the whole address space at once, and Windows tears down Outlook's references to the dead client with it.

**OUTLOOK.EXE is never in the killed tree.** The only `Process.Start` on this path starts the COM host. Outlook is
started by COM, so its parent is `svchost.exe`, and the child itself starts no process. No store is left half-written.

What the kill does cost is the caller's certainty:

- **A request that went down with the child** says whether it may be repeated, from the same `ComSessionOperations` as
  above. A read may. After a change the outcome is UNKNOWN and the caller has to look first: "retry it" over a killed
  `TrySendDraft` would be advice to send twice.
- **A killed send** says that the mail may be in the Outbox and writes a `send_outcome_unknown` audit line. A `send`
  repeated with the same id reads that line and the draft's state, and answers `already_sent` for a mail that went
  out.

**There is no polite stop request, because a child that hangs could not read it.** `ComHostServer.ServeAsync` calls
`Invoke` inside its read loop. A child that is not hung is let go in order: the parent closes the pipe and waits
before it terminates, so that the child can leave on the end of the stream. That is 250 ms when the child is replaced
with a caller waiting (`CleanExitGraceMilliseconds`), and 2000 ms when it still has Outlook to release
(`ShutdownExitGraceMilliseconds`).

## The breaker

With a bound per call alone, every request pays its full deadline to learn what the one before it learned. Measured
against an Outlook that really hung, with a deadline of 120 s: `list_accounts` took 120.2 s each time. With the
breaker it took 0.0 s.

So the supervisor remembers. After two timeouts in a row it refuses every COM request at once for 30 s, as
`OutlookUnresponsive`, and then asks one cheap question itself, `GetProfileName`. The caller's own request would cost a
whole deadline at the end of every pause. The deadlines ended the child, so the question goes to a new one, which has
to connect first: it gets the 180 s of a connection. A caller waits for it at most 5 s and is refused then, while the
question goes on, and every caller that comes meanwhile waits for that same one. It is about an Outlook that runs, so
it starts none. Any call that succeeds closes the breaker, also one whose caller has left, so a user who restarts
Outlook is noticed without more.

**Not every expiry counts** (`ComHostPolicy.TimeoutIndicatesUnresponsiveness`). A caller that hands in a budget below
its class's deadline - the check of recent mail, the thread walk, the reads of a batch of moves - says how much of ITS
work it will pay for. Running out of that says that the work was big, not that Outlook is deaf. A class deadline does
count, and so does a change that was sent. The 5 s of `outlook_health` do not. The kill and the new child come either
way.

## Asking Windows first

Even so the first caller would pay for what Windows already knows. So a gate that needs no COM stands in front of
every request (`ComHostSupervisor.GateOutlookLiveness`). Windows tracks whether a window's thread serves its message
queue and says so in microseconds (`IsHungAppWindow`, read by `OutlookLiveness`); `OutlookStartPolicy` adds whether
Outlook has settled since it started (next section). What the gate finds:

- **Not responding** - refused at once, as `OutlookUnresponsive`. No child, no budget spent.
- **Starting, settling or closing** - a warm-up connects in the background, and a tool's call waits here, before a
  child has it, and looks again every half second (`InvokeWhenReadyAsync`). A start that hangs or fails ends the wait
  with its reason. `outlook_health` does not wait: it says that Outlook is starting. To an Outlook that is closing
  nothing connects, and what is connected lets go of it (**Lifetime**).
- **Not running** - that warm-up starts Outlook, at most once per 20 s (`AutostartCooldownMilliseconds`), and the call
  waits for it in the same way. While OutlookAI's setup runs nothing is started, and the answer is
  `OutlookUnavailable`.
- **Ready** - the request goes on, to the breaker and then to the child.

**Asking how things are never starts Outlook.** A person who closed it does not want it back because an AI asked for
its health. So two kinds of request are refused when Outlook does not run, and wait for no start: every question with a
limit of its own that is no work (`asksHowThingsAre`: all of `outlook_health`, the profile's name for
`list_signatures`), and the reading of a folder mail by mail (`ReadFolderRows`,
`ComSessionOperations.NeverStartsOutlook`), which can run beside the searches with nobody waiting for it. Outlook can
close between this look and the connection, so the request carries the rule along (`OnlyWhileOutlookRuns`) and the child
attaches only. The same holds for every question of the supervisor's own but the one that the gate sends to start
Outlook.

Against the same hung Outlook the first call then took 0.6 s for `outlook_health` and 0.04 s for `list_accounts`, and
70 calls in a row and 12 at once started no COM host.

**Why a start has a cooldown.** OutlookAI had started that hung Outlook itself, 39 s after an earlier start. What
probably happened: a deadline killed the COM host, the last COM client of an Outlook without a window; Outlook began
to exit, and the next request started it again on top of the one still leaving. That is inferred from the process and
the event log, not proven.

## Starting Outlook without racing its add-ins

**The trap** (`Docs/research/outlook-start-hang-2026-11-15.md`). A server that starts Outlook over COM and reads every
store within its first second can lock Outlook up for good. In a COM start Outlook loads its add-ins at once and opens
stores only when asked. While it opened an Exchange store for such a call, the Teams Meeting add-in called back into
it from another thread, and Outlook's main thread deadlocked on itself. Its every window was hidden: the user could
not see or close it, and every start of Outlook was handed to it.

**Settle before a mailbox is opened.** A connection opens nothing in an Outlook until it has settled
(`OutlookStartGuard.AwaitSettled`):

- it is at least 20 s old (`OutlookStartPolicy.MinimumAgeMilliseconds`);
- the add-in's start-up stamp is there (`HKCU\Software\OutlookAI\AddIn`, written last in `ThisAddIn_Startup`). An
  older add-in that writes no stamp is recognised by its tuning reconcile's time, and one that is not set to load is
  not waited for;
- its main thread is idle, which is measured: the owner of Outlook's hidden `mspim_wnd32` window uses at most a tenth
  of a 500 ms sample and answers `WM_NULL` within a second.

The wait keeps the messages of the connection's STA thread flowing (`PumpedStaRunner.PumpedWait`). An Outlook that was
not running is waited for AFTER `Outlook.Application` is created, which starts it and opens nothing. One that was
running is waited for BEFORE, because that same call blocks with no limit against a hung Outlook. The wait narrows the
race and cannot close it: another add-in's own calls are outside OutlookAI's reach. An Outlook that ends during the
wait ends the wait, also when the next one is there at the following look: the time the first one had says nothing
about how far the second is.

**One connection at a time.** Every chat runs its own server. A connection holds `OutlookStartLock`, a mutex of the
Windows session, from before it looks whether Outlook runs until it is connected. So of several servers asking a
closed Outlook at once, one starts it and the others wait, then attach. The mutex is no queue: a connection that has
waited 150 s without its turn says that other sessions were connecting, because that says nothing about Outlook.

**A limit on "starting".** After 120 s (`OutlookStartPolicy.StartingLimitMilliseconds`) an Outlook that never had a
window is reported as not responding, and so is a connection that has stood that long in one start-up step while its
process runs. An Outlook that responds but has not met every settle condition by then is used anyway: there is no
start-up left to race. An Outlook that had windows and has none is closing; it has the same 120 s to end, because no
new Outlook opens before it has.

**The record** (`OutlookStartRecord`, `HKCU\Software\OutlookAI\OutlookStart`) holds the connection's step and since
when, which server started the running Outlook, and when it was first seen not responding or with a window. Every
OutlookAI process of the user reads it, so a server that did not start Outlook can still say who did.

**Two clocks.** Windows and the record give times on the PC's clock. When somebody sets that clock back by an hour, a
running Outlook looks "0 s old" for an hour, and no tool would reach it. So each server also counts on
`MonotonicClock` for how long it has seen this Outlook, this step and this closing, and the longer of the two holds
(`OutlookSeenClock`).

**The report.** OutlookAI never ends Outlook. It says what is stuck and why, the process ID, how to end it in Task
Manager, and what that risks (`OutlookHangReport`, raised as `OutlookNotRespondingException`, `OutlookUnresponsive` to
the agent). `McpServer/README.md`, "Starting Outlook, and an Outlook that is stuck", has the cases and the fields of
`outlook.start`, and "The start log" what `outlook-start.log` holds.

**Without Outlook there is no search.** A search compares the index with Outlook's own numbers before it answers. So
where a request ends here, `search` and `thread` refuse, with the reason `outlookDoesNotAnswer` and the next step the
failure itself names (`IOutlookAway`).

## Lifetime

Two independent guards end the child with its server. Without them processes stay behind: one PC had 18 orphaned ones,
each attached to Outlook.

1. A Windows **job object** with `KILL_ON_JOB_CLOSE` (`ChildJobObject`). The kernel ends the child when the parent's
   handle closes, also after a hard kill, where no clean-up code runs.
2. A thread of the child waits for the parent to end, for the case where the job could not be made. The child then has
   the 2000 ms of a shutdown to let go of Outlook, and that thread ends it when a call that hangs keeps it longer.

### Orderly shutdown

Those guards end a child; they do not let it leave tidily. It releases its Outlook references in its own `Main`, which
runs when it exits by itself and not when it is terminated. An app ends its server by closing stdin; requests that are
still open get their answer first. Then `Program` ends the server, in a `finally` around `RunAsync`, in this order:

1. `RunningCalls.EndAsync` tells every call to stop. One that waits for its turn never happens. A change that Outlook
   has is waited for, up to 10 s, so that it has its line in the audit log.
2. `ServerRuntime.ReleaseOutlookResources` disposes the gateway, and never makes one that no call had asked for.
   `ComHostSupervisor.Dispose` closes the pipe, gives the child its 2000 ms to release Outlook and leave, and then
   terminates it.

That covers stdin closing, Ctrl-C and SIGTERM, and an exception escaping the host. It cannot cover `TerminateProcess`,
a `FailFast` or an unhandled exception on a background thread. There the job object ends the child, and a change made
just then has no line.

**What a kill leaves behind.** Outlook stays usable. A program that held its `Application`, `NameSpace` and a folder,
and in a second try a hidden Explorer too, was ended with `TerminateProcess`: the next client had Outlook after 0.37 s
and a folder after 0.05 s, both times. After a COM host was killed, the next server's `list_folders` answered in 1.0
s, and an Outlook with a window open was gone within 0.3 s of File > Exit or `Application.Quit()`. What does survive
is a hidden pin, and that keeps Outlook up (below). So an orderly exit buys that the session leaves the registry,
closes the pin when it is the last one out, and takes back its event sink.

### When a child has to let go of Outlook while the server goes on

Two cases, one act (`ComHostSupervisor.LetGoOfOutlook`): the child is ended in the background, with the 2000 ms of a
shutdown to release Outlook, and the next request that needs Outlook starts another.

- **Another program told Outlook to quit** (`Application.Quit()`) while the child was connected. Outlook then does not
  end before the last program that uses it has let go, and its Quit event does not come. The gate sees it closing and
  does it, at the first request that finds no other at work in the child, also when it has been closing for longer than
  the 120 s and is reported as stuck. **A server whose chat is idle lets go only at its next call, or when its app ends
  it**, and that Outlook stays until then. A person's close is not this case:
  the child hears the Quit event, lets go by itself, and Outlook is gone in a second or two
  (`T2/LiveDisconnectRecoveryTests`, 11 of 11 runs).
- **A connection gave up on Outlook** (`OutlookNotRespondingException`). It holds objects that it cannot release,
  because a release is a call into the Outlook that does not answer.

### When a child ends by itself

A crash is counted as a restart, stands in `outlook_health` with its exit code and the operation it was at, and has a
line in the start log (`host.ended`). The request that was with it gets that cause. Whenever a child is gone, or says
that Outlook is, the server also drops its lists of mailboxes and folders (`IComGateway.OutlookGone`): the next
Outlook can run with another profile.

**Which process is the Outlook of a session** is settled once, when it connects: the one whose start was waited for. Its
end is what the session watches, and `outlook_health` looks at the same one. While one Outlook ends and the next one
starts there are two, and without an id `OutlookProcesses.TheOne` names neither.

### One pin, shared, closed by the last session out

An Outlook without a window ends when its only compose window closes, a draft's hidden one included. A hidden
Explorer, the pin, keeps it up, and has to be closed again at the end. That is the job of a **per-user session
registry**, `%LOCALAPPDATA%\OutlookAI\outlook-sessions.txt`, changed only under a mutex for that file
(`OutlookSessionRegistry`; its rules are `SessionRegistryRules`, pinned by `T1/OutlookSessionRegistryTests`). The file
is tried three times, 20 ms apart, because a scanner can hold it for a moment. A change that could not be written even
so, or for want of the lock, stays in the process that made it and is written with its next one. Until then the other
sessions do not know of it, and one that leaves can close the pin under this one.

- **Every COM session joins it** when it connects and leaves it in `Dispose`. One whose process is gone is removed by
  the next change anyone makes. Who started Outlook is not in it but in the start record
  (`OutlookStartRecord.StarterOf`).
- **No pin at connect.** The first compose that needs one makes it (`EnsureComposeSurfacePin`: a new draft, a reply or
  forward, `update_draft`), under the lock and only when Outlook has no Explorer. It is recorded by its window handle,
  and every session uses it.
- **The last session out closes it**, whoever made it, and only while its window is hidden: a pin that a person made
  visible is their window now. A dead session's pin is taken over, never closed under the living. A session that did not
  get the lock cannot tell whether it is the last, so it leaves the pin for the next one.
- **A session that hears Outlook's Quit closes it**, whatever else is attached, so the user's exit wins.
- **What shows a window to the user first asks whether an Explorer is a pin of any process** (`IsRecordedPin`); the
  last measurement below says why.
- **That Word is loaded is recorded per Outlook process**, so the loading that a window-less Outlook needs before a
  draft can be written happens once (`ComposeSurface`).

Two things are accepted, because neither costs mail, a hang or a wrong answer. A pin whose every session was killed
stays until the next session comes and goes; `outlook_health` names it as a problem, and File > Exit ends Outlook
meanwhile. And what Outlook's own "Exit Now" on the tray icon does while a pin is there has not been measured.

### Pins left behind, measured

The numbers behind those rules (Office LTSC 2024, 16.0.17932.20996). They show what happens without a shared registry:
each session here made a pin of its own at connect when it found no Explorer, and closed it only if it had started
Outlook.

| Outlook when the sessions connected | Pins made | Pins left after every session had ended |
| --- | --- | --- |
| the user's visible window, 11 sessions | 0 | 0 |
| not running; one session starts it | 1 | 0 - its normal exit closed it, and OUTLOOK.EXE left at once |
| not running; a second session attaches during the start | 2 - both found no Explorer | **1** - the second had not started Outlook and kept its own |
| not running; the starter's COM host is killed after it pinned | 1 | **1** |
| without a window, started by a plain COM client; three sessions at once | 3 | **3** |

What a pin left behind does:

| | No pin left | A pin left |
| --- | --- | --- |
| Outlook on its own | exits the moment the starter's pin closes | **stays up**, without a window, with nothing attached |
| `Application.Quit()`, no window open | - | **still running 120 s later** (3 of 3) |
| the user opens a window, then File > Exit | exits in 0.3 s (2 of 2) | exits in 0.3 s (2 of 2) |
| the user opens a window, then `Application.Quit()` | exits in 0-0.3 s (3 of 3) | exits in 0.3 s (1 of 1) |
| the user opens a window, then its close button | exits in 0.2 s (1 of 1) | **still running 120 s later**, invisible (2 of 2) |

Closing the hidden Explorers ended each such Outlook within 0.3 s (4 of 4). And one session ended another's Outlook:
with A the starter and B attached, A's normal exit closed A's pin, and OUTLOOK.EXE left at once under B.

**`ActiveExplorer()` can return a pin.** It did once the user had opened a window over a pin and closed it (2 of 2).
The two calls `EnsureVisibleExplorer` makes on an Explorer, un-minimise and `Activate()`, then made the pin's window
visible, and the user's close of it ended OUTLOOK.EXE in 0.5 s.

## Error contract

A failure sets MCP `isError: true` and carries a machine-readable body (`OutlookTools.Error`).

**One trap is easy to miss.** The SDK rethrows `OperationCanceledException` only when the **request's** token fired. A
cancel by the server has another token, so it would fall through to the SDK's own handler, and the client would read
only "An error occurred invoking 'search'.". `GuardAsync` therefore catches `OperationCanceledException` itself and
tells the client's cancel from any other.

**Arguments are looked at before the SDK reads them** (`Tools/ToolArguments.cs`), because that comes before
`GuardAsync` and would end in the same bare sentence. A name the tool does not have, a required argument that is not
there and a value of the wrong type are each refused as `InvalidArgument`, by the name of the argument.

### Crossing the boundary without losing the error

An exception cannot cross a process. The child renders it as four fields - type name, message, HRESULT and the reason
of a refusal - and the parent rebuilds the closest type from the switch in `ComHostErrorMapper`.

The rebuilt exception says itself what the agent is told (`IKnownFailure`), and the reason is there for one whose answer
goes by it, such as an Outlook that setup keeps closed (`OutlookUnavailableException`).

The child calls the session by reflection (`ComHostServer.Run`), and .NET can wrap what the target throws in a
`TargetInvocationException`. A wrapper that gets through is silent: every deliberate message becomes "Exception has been
thrown by the target of an invocation.", and the rebuild after a disconnect, which looks at the type, never runs. So it
calls with `BindingFlags.DoNotWrapExceptions`, and T1 `ComHostErrorFidelityTests` checks the outcome for every operation
of `IOutlookSession`. It checks both ways a failure travels, because most of the contract does not throw: it returns
null and sets `out string? error`, inside a frame that succeeded, and the service layer decides by that token.

**A new exception type in the COM layer needs its `case` in `ComHostErrorMapper`.** No compiler relates the two, so
`check-pinned-constants.ps1`, check 10, compares the switch with every exception that `ComHost/Host`, `Core/Com` and the
folders it calls make; one that is always caught before stands in its list, with what catches it. A type the switch
does not name arrives as `ComHostRemoteException`, whose `RemoteType` still gives the agent the child's own word for it.

**A message too large to frame is refused, not fatal.** `EncodeFrame` refuses a payload over `MaxFrameBytes` (64 MB).
The child answers that with a `ComHostResponseTooLargeException` that names the operation, the size and the limit, and
goes on serving. The agent gets a `ResponseTooLarge` error: ask a read for less, and after a change, which did run,
look before repeating it. A request that large is refused in the server, and says that nothing was sent and nothing
changed.

`ComHostFrameMeter` keeps the largest payload seen in both directions, per SERVER process, so it survives a new child;
`outlook_health` reports it beside the limit. The largest measured is 10,734,599 bytes, from one store of 20,000 mails
outside the index.

A sweep's mail text is bounded where it is read (`OutlookComSession.SweepBodyCharsCap` and `SweepBodyBytesBudget`).
What the child reads for `read` is not, on purpose, though `read` can return about 0.5 MB: it counts `bodyTotalChars`
over the whole body and `body_offset` pages through it, so a cut in the child would make the total wrong and the end
unreachable.
