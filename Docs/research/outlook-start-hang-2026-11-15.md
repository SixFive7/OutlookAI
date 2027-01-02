# An Outlook that locks up while it starts

What is known of the one hang of Outlook at its start that an OutlookAI server had a part in, for whoever has to judge
another one. [`McpServer/Docs/com-host.md`](../../McpServer/Docs/com-host.md), "Starting Outlook without racing its
add-ins", has what OutlookAI does against it. This note goes when the watch in `TODO.md` ends.

Seen once, on a workstation with Office 2021 (Click-to-Run), a cached Exchange profile and the Teams Meeting add-in.
Read off that PC: its event logs, its processes and threads, and the chains in which the threads waited for each
other. What is marked *likely* was concluded from those and not proven.

## What it looked like

- Outlook was closed, and an agent called `list_accounts`. The server started Outlook over COM, so it had no window,
  and opened its mailboxes within a second. Outlook had just loaded its seven add-ins.
- About five seconds later its main thread stopped for good. The process used no processor time, and it never showed a
  window.
- Every start of Outlook by the user was handed to that process, so nothing appeared.
- Interrupting the agent's call did not help: the server's own call into Outlook went on waiting.
- Ending `OUTLOOK.EXE` helped. Eight servers ran on that PC, and each of them could start Outlook.

## The cause, as far as it is known

*Likely*, by the stack of the main thread and the chains of waiting threads, with Microsoft's public symbols:

1. To answer the server's first call, Outlook opened the Exchange mailbox's file on its main thread and took a lock in
   `OLMAPI32!HrCreateOfflineObj`.
2. Inside that it asked the Network List Service for the cost of the network, over COM. A thread that waits for such
   an answer goes on serving calls that come in.
3. In that moment the Teams Meeting add-in asked Outlook for the user's address from another thread. That call ran on
   the main thread too, on top of the first, and waited for something the first one held.
4. Neither could end. 41 threads stood behind them, 31 of them at that one lock.

So three things have to meet: a call that opens a mailbox on the main thread, a call out of Outlook inside it, and a
call of an add-in in that moment. The next start, half an hour later, went well.

**Ruled out:** programs at different levels of rights, the new Outlook, an update of Office, a crash, a busy loop, the
Network List Service itself (another program had its answer in 108 ms), an add-in that Outlook had disabled, no
network, and another program that called into Outlook.

**Not known:** which call of the server the first one was, and what the second one waited for. No test machine has
Teams, and only the one with Exchange has an Exchange mailbox's file, so it was never made to happen again.

## When it comes back

Read `%LOCALAPPDATA%\OutlookAI\outlook-start.log` on that PC: the step in which the connection stood, how its wait for
Outlook to settle ended, and whether Outlook stopped before or after OutlookAI's first call.

## What the wait costs

OutlookAI opens no mailbox before Outlook has settled. Measured on two test machines (Office LTSC 2024, no Teams):

| | Outlook was closed (8 starts) | Outlook ran for minutes |
|---|---|---|
| The wait for Outlook to settle | 18.0 to 18.6 s | 20 to 37 ms |
| Outlook's age then | 20.0 to 20.5 s | |
| The whole connection | 21.2 to 22.2 s, without the wait about 4 s | |

Each time the age of 20 seconds was the last condition that was met. The add-in reported that it had started 6 to 28 s
after the start of an Outlook that was opened with its window, and once 171 s, on a day when Outlook started slowly.
The wait ends after two minutes whatever the add-in has done.
