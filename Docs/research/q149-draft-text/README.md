# How the text of a draft is written: the measurement

OutlookAI writes the text of a draft through Outlook's Word editor, in a compose window that nobody sees. This
measurement asks what that costs in an Outlook without a window, whether the editor can be had without activating that
window, and whether a draft that is written as HTML, without an editor, looks the same. `ComposeSurface` and
`OutlookSessionRegistry` rest on the answers. They were measured on Office LTSC 2024 (16.0.17932); the cells L1, L2
and W2 to W7 on the unindexed and on the indexed test guest, which agreed in every cell, and the cells P on the
unindexed one alone.

The code is in the test project: `T2/LiveQ149*Tests.cs` are the live tests, `T2/LiveQ149Fixture.cs` their shared
state, `T2/Q149ComposeMeasurement.cs` the names of the cells, the comparison of two drafts and the gate, and
`T2/LiveComposeProbe.cs` what watches windows, the foreground and the keys.

## Running it

It starts and ends Outlook dozens of times and takes more than an hour. So every test of it writes one `NOT RUN` line
in a run that did not select the measurement alone (`Q149RunGate`):

```
pwsh -File Testbed/host/Invoke-LiveTierOnGuest.ps1 -Kind Unindexed <commit> -FilterSuffix '&FullyQualifiedName~OutlookAI.McpServer.Tests.T2.LiveQ149&FullyQualifiedName!~Smoke' -SkipHubReset -RunTimeoutMinutes 180
```

- `&FullyQualifiedName~Smoke` runs every cell once, to see whether the harness still works.
- Each cell without a window is a test of its own, so a run can take a few of them by name:
  `&(FullyQualifiedName~.L1_|FullyQualifiedName~.L1c_)`. Take the cells P and the cell Q211 in separate runs: of a run
  whose test process does not end nothing comes back.
- **Every attempt is one line** `Q149-ATTEMPT {...}` in the test output and the TRX file: the cell, Outlook's version,
  how it was started, its windows, what the editor answered, the foreground, how Outlook ended, and for an edit
  whether another program reads the new text in the stored draft. It holds counts, offsets, hashes and the run's own
  words, never a subject or a text.
- Every draft is made in the test mailbox with the test tag and the run's marker. Outlook is ended in order, never
  killed.

On another Office version the cells to run first are L1, L2, W7, P1 and P3: they say whether the pin is needed,
whether the editor is refused, and whether one activation is enough for every later draft.

## An Outlook without a window

Each trial starts Outlook through COM, without a window. "The promotion" is what `ComposeSurface.PromoteForWordEditor`
does: it activates the draft's hidden window and hides it again.

| Cell | What it does | Times a guest | Result |
| --- | --- | --- | --- |
| L1 | the product writes a draft, without the hidden Explorer that keeps Outlook up (the pin) | 20 | Outlook ended with the compose window, 20 of 20 |
| L1c | the same with the pin | 5 | Outlook went on, 5 of 5 |
| L2 | the editor of a compose window that was never activated, read once | 10 | refused (`0x80004005`), 10 of 10; its close ended Outlook |
| W2, W3 | the same, read again for 30 s, or from 180 s after the start | 10, 3 | refused every time |
| W4, W5 | the compose window, or the pin's, shown by Windows and not by Outlook | 10, 10 | refused every time |
| W6 | the promotion once, then ten drafts read without it, saved with `CurrentItem.Save()` | 3 starts | the editor at the first read, 30 of 30; the edit kept in none |
| W7 | as W6, with the "Message" form page added and `Close(olSave)` | 3 starts | the editor and the edit, 30 of 30 |

- **The pin is needed** for as long as a draft goes through an inspector (rule D1).
- **One promotion is enough for an Outlook process** (rule D2). Waiting for the editor does nothing, and neither does
  a window that Windows shows.
- The promotion is on the screen: 768 x 519 pixels for 130 to 646 ms.
- **The form page of W7 may not stay in a draft.** Outlook sends such a mail as plain text with a `winmail.dat`, 72 of
  72 read at the guest's mail server. So the product loads Word with that page in a draft it closes without saving
  (`ComposeSurface.LoadWordUnseen`), and makes an edit count in another way (`DraftEdit.MarkChanged`).

## An edit without an activation

In an Outlook that shows a window, 20 drafts a cell on each guest, each opened again by another program:

| Cell | How the edit is saved | Kept |
| --- | --- | --- |
| B0 | with the activation, `CurrentItem.Save()` and `Close(olDiscard)` | 40 of 40 |
| B1 | without it, `CurrentItem.Save()` and `Close(olDiscard)` | 0 of 40 |
| B2 | without it, `Close(olSave)` | 0 of 40 |
| B3 | without it, with the "Message" form page first, `Close(olSave)` | 40 of 40, with the fault named above |
| B4 | Word's `Document.Save()` | not once: it showed a window and did not return in 180 s |

So a compose window that was never activated gives its editor, and Outlook has to be told that the mail changed (rule
D3).

## A draft written as HTML

The same text and signature, written by the product and as HTML with the product's own `<head>` borrowed: new mails,
replies, forwards, updates, and as received. **None looked the same** (rule D4): 4 to 7 differences in a new mail and
21 in a reply or a forward, in the better of two ways of styling. A new item without an inspector holds 241 bytes of
HTML and no stylesheet at all. What it would take to copy Word in full is in
[`McpServer/README.md`](../../../McpServer/README.md#how-a-draft-is-composed), "Ways that were measured and are not
used".

Text typed by a person in Outlook's own compose window (cell Q211) is a paragraph for each line, in the style
"Normal", with no space before or after. In a reply and a forward one empty paragraph stands between it and the block
of the quoted mail.

## The product's own drafts

| Cell | What it does | Result |
| --- | --- | --- |
| P1 | ten drafts in each start of a window-less Outlook, then the session ends | the promotion at the first draft only, 12 of 12 starts; the other 108 read the editor directly and showed nothing. The last session closed the pin, and Outlook ended 0.4 to 1.4 s later |
| P2 | two sessions in one Outlook | one pin for both; the first to leave kept it, the last closed it |
| P3 | an Outlook that shows a window | every draft read its editor directly and made no pin |
| P4, P5 | P1 and P3 while a person types | all 1,090 keys arrived where they were typed |
| P6, P6c, P7, P9 | the same with Windows' default foreground lock of 200 s run out | the promotion took the foreground once in 12, and kept it on a hidden window. What made it happen is not known. Drafts read directly took it in none |
| P8 | the controls | the instruments see a loss of the foreground, 3 of 3 |

- These numbers are of a product that promoted at the first draft of every Outlook. Today that is what happens only
  when Word did not load with the form page.
- The guests have a foreground lock that never runs out (`SPI_GETFOREGROUNDLOCKTIMEOUT` is 2147483647 ms), and Windows
  11 sets the same in every session. So P6 to P9 put 200 s in effect for the session and put the old value back.
- Windows announces Outlook's windows as the foreground at most drafts without making them so. Go by
  `GetForegroundWindow` and by the keys, never by `EVENT_SYSTEM_FOREGROUND` alone.

**Not measured:** Office LTSC 2021 and Microsoft 365 Apps with these cells, and the cells P9c and P9d.
