# Q223, part A: Outlook's Word editor in a window-less Outlook, unseen - the measurement

**What came of it.** The maintainer chose way 2a on 2026-12-28 (question 223, answer a): a draft's editor through the
"Message" page. A draft that is kept with the page is sent as `winmail.dat` (below), so what is built uses it once per
Outlook, on a draft that is opened for it, closed without saving and opened again to be written: Word is loaded then, and
every draft in that Outlook has its editor without the page (`../../live-tier-on-the-vm.md`, section 4.22). What these
runs found beside their question is built too: every saved draft is read back, and keys typed in Outlook at that moment
are taken out of the draft's recipients.
"Today" and "the product" below mean OutlookAI as it was on 2026-12-21.
This file is the measurement as it was written down then. Its own test code (`T2/LiveW223UnseenEditorTests` and the
`W223` files) was made for these runs alone and is not in the repository.

**Corrected on 2026-12-28: a draft must not get the "Message" page if it is kept.** Every mail read at the test guest's
mail server that was made with the page left Outlook as `winmail.dat`, which only Outlook can open, and no mail made
without it did (run `20261228-072243-indexed-98f8b8545f01`, Office LTSC 2024). The page stays in the saved draft as a
form of its own, and Outlook then packs the mail for Outlook alone when it is sent. The runs below did not see it, for
two reasons. They read what arrived in Outlook, which unpacks such a mail itself; the sign was there, a signature
picture of 3779 bytes that Outlook hides where today's draft arrived with 222 bytes, and S16 and S16b took the wrong
one of the two for the odd one. And the check for form properties of that time took a property it could not read for one
that is not there, so "no form-definition property on any stored draft" below is wrong. What the runs measured of the
window, the editor and the keyboard stands: the page does load Word unseen.

**The question.** Question 223 of 2026-12-21: OutlookAI drafts
through Outlook's Word editor, and in an Outlook that a program started without a window (the notification-area
icon, `OUTLOOK.EXE -Embedding`) it shows a compose window for a moment once per Outlook start to get that editor -
the flash - and the window can take the keyboard. Part A asks whether Outlook's own Word editor can be had in that
state with nothing on the screen and the keyboard untouched, and if not, what the best honest alternative is.
Part B (drafts without Outlook's editor) is another agent's.

Every claim below is `[MEASURED]` on the run it names unless marked otherwise. The trials ran on Office LTSC 2024
(16.0.17932) on the frozen-clock test guests, but for V1 and V2 of 2026-12-26, which ran on Office LTSC 2021 at the
owner's own version (16.0.14334.21116): "The form page on Office LTSC 2021" below.

## How one trial runs

- One trial is one fresh Outlook. The S7 stop ends any Outlook; the trial starts it again as the way says: by COM
  (`OUTLOOK.EXE -Embedding`, no window, the notification-area icon - OutlookAI's start today), or as a program,
  minimised without activation (`SW_SHOWMINNOACTIVE`) or hidden (`SW_HIDE`). From commit `1aa8f6db` on, a program
  start is made by a helper process that never held the foreground, as OutlookAI's server would make it; before that
  (D1, D4) the test's own process made it, and that process holds the person's window.
- Two tagged drafts are saved in the test mailbox's Drafts without any window. For a COM start the product's pin is
  made: an Explorer on the Inbox, never displayed.
- A small window of the test's own stands for the person's program and holds the foreground and the keyboard. It
  counts its own deactivations, and a 10 ms poll records whatever else has the foreground (`EVENT_SYSTEM_FOREGROUND`
  alone is not trusted: Windows announces foreground changes it then refuses).
- Windows' foreground lock decides whether a program that asks for the foreground gets it. The decisive trials
  alternate two regimes: the lock set to 0 - the state a program that lowers the lock leaves, and the state a 200 s
  lock leaves 200 s after the person's last input - and the guest's own lock, which never runs out. Windows 11 starts
  every session with that lock, 2147483647 ms, whatever the registry's `ForegroundLockTimeout` says (200000 on the
  guests and on the owner's PC); a program can lower it for the session, AutoHotkey being one known to set 0
  (Stack Overflow, question 73735129 and its answer 73758616 - a community source, not Microsoft's; the owner's PC
  read 2147483647 at 10:10 and 11:14 on 2026-12-21). The survivors add the person typing under a 200 s lock, a
  real 215 s quiet spell under a 200 s lock, the person typing with the lock at 0, and two defences a server could
  use when the lock has run out: input that moves nothing (which starts a 200 s lock's time again) and the lock's
  time-out raised for the moment of the way and put back.
- The way is tried on the first draft and its editor read (`Inspector.WordEditor`, re-read for 1.5 s); the document
  is checked to be this draft's by its old text. Where the way shows the user his draft (way 9), the text is
  replaced and the window left standing 1.5 s.
- Then the second draft is drafted OutlookAI's direct way: the "Message" form page, one read of a never-activated
  inspector, the edit, `Close(olSave)`. That says whether the process is unlocked for every later draft.
- Every edited draft is read again at the end from a fresh Outlook through another client: is the new text stored,
  the old gone.
- The places Outlook keeps for its next message window and main window (`HKCU\...\Outlook\Message\Frame` and
  `Office Explorer\Frame`) are read at each trial's start and end (from commit `30f4d17a`); a change is recorded and
  the run's first reading put back.
- Where the person opens Outlook in a trial, the program that holds the foreground starts OUTLOOK.EXE through the
  shell with no arguments, shown normally - what the Start menu, a desktop shortcut or a taskbar button does. A click
  on Outlook's icon in the notification area was not tried in any trial.

## The film

- The whole screen is filmed through the start, the way and the later draft: DXGI desktop duplication, which hands
  over every composed picture and counts the ones it had to skip (on these guests the picture is in system memory,
  "dxgi-mapped"), else GDI copies.
- Each picture is compared pixel by pixel with the still screen at the step's start, in zones: the person's window,
  the ring of its shadow, the taskbar's buttons, the notification area with the clock, and the rest - the desk. Any
  changed pixel counts. The pointer is not in the pictures.
- The ring has a zone of its own from commit `075fbc0f`: Windows draws a wider shadow around the window that holds
  the foreground, so when the person's window loses or wins it, a box of about 400x222 around it changes. The runs
  before that count it as desk; the readers flag a desk change wholly inside that box (`deskIsTheRing`).
- From commit `075fbc0f` the film also reads what desktop duplication calls changed for each picture (its dirty and
  moved areas, `GetFrameDirtyRects`/`GetFrameMoveRects`). They accumulate between two pictures the film takes, so a
  window that came and went between them still leaves its area there.
- The film's proof (D0): a window of the test's own, orange, 200x100, shown for one composed picture, and a quiet
  five seconds. In the smoke run it was in the pictures **0 of 20** times, with no picture skipped (2 pictures per
  flash, 16-48 ms apart). Either the flash never reached the screen - a window shown and painted and hidden after one
  `DwmFlush` - or the pixels missed it. From `075fbc0f` the proof flashes four kinds in turn, ten each: shown for one
  composed picture, shown for three, a window painted at alpha 0 beforehand and made opaque for one composed picture
  (whose pixels are there from its first picture), and the control, an alpha-0 window shown and hidden that is never
  opaque. The count of pictures the desktop window manager composed while each was shown is recorded.
  **Result on `OutlookAI-Unindexed3` (U1, S0), ten of each:** as on the indexed guest below, except that the window
  shown for one picture was in the pixels once of ten.
  **Result on `OutlookAI-Indexed` (B1, S0), ten of each:** the window painted beforehand and opaque for one composed
  picture was in the pixels 10 of 10 and in the changed areas 10 of 10; shown for three pictures, 10 and 10; shown
  for one picture, 0 of 10 in the pixels and 10 of 10 in the changed areas; the alpha-0 control, 0 of 10 in the
  pixels and 10 of 10 in the changed areas; five seconds of a still screen, no changed area. So the pixels catch a
  window that was on the screen with its content for one picture, and nothing that was not; a window shown for one
  picture before it had painted left no pixels, most likely because it never reached the screen with any content
  (not proven), which is also the likely reason the smoke run saw 0 of 20. The changed areas catch every window
  Windows composed, visible or not: where they name only the person's window or an alpha-0 window, nothing of
  Outlook's could be seen.
- Kept pictures: JPEG files of the pictures that differ (at most 8 per step), zipped per test into the run's results.

## Results

### Decisive trials, Office LTSC 2024, guest `OutlookAI-Unindexed`

Smoke run D1 (one trial of every way, lock run out) and D2 (four trials each of the reads and loads, the two
regimes in turn). Table by `.work/223/table-runs.ps1`; per-trial rows in `results/`.

| way | what | n | editor had | the mail's own | later drafts direct | Outlook drew on the desk or the taskbar | the person lost the foreground: run out / machine |
|---|---|---|---|---|---|---|---|
| C0 | nothing done: the editor of a never-shown inspector read | 5 | 0 | 0 | 5 | 0 | 0/3, 0/2 |
| C1 | today's promotion (park, `Activate()`, hide) | 1 | 1 | 1 | 1 | 1 | 1/1 |
| C2 | `Activate()` alone | 1 | 1 | 1 | 1 | 1 | 1/1 |
| 1a | Word's document asked of its own hidden window (`_WwG`, `OBJID_NATIVEOM`) | 5 | 0 | 0 | 5 | 0 | 0/3, 0/2 |
| 1b | the same, with the "Message" form page added first | 5 | 5 | 5 | 5 | 0 | 3/3, 0/2 |
| 2a | the "Message" form page added before the read | 5 | 5 | 5 | 5 | 0 | 3/3, 0/2 |
| 2b | `SetCurrentFormPage("Message")` before the read | 5 | 5 | 5 | 5 | 0 | 3/3, 0/2 |
| 2c | the form page added, set current, hidden and shown again | 5 | 5 | 5 | 5 | 0 | 3/3, 0/2 |
| 3a-3h | saved as .doc, .mht, .rtf, .htm; body format to RTF and back; RTF body read and written; other item types' inspectors; the hidden main window's reading pane | 5 each | 0 | 0 | 5 | 0 | 0/3, 0/2 |
| 4a | the messages of an activation sent to the hidden inspector | 5 | 5 | 5 | 5 | 0 | 3/3, 0/2 |
| 4b | the same messages sent to Word's own windows too | 5 | 0 | 0 | 0 | - | Outlook crashed 5 of 5 |
| 5a, 5d | `WindowState` minimised, nothing displayed (inspector; hidden main window) | 1 each | 0 | 0 | 1 | 0 | 0/1 |
| 5b, 5c, 5e, 5f | minimised, then `Display`/`Activate` (inspector; main window) | 1 each | 1 | 1 | 1 | 1 | 1/1 |
| 6a, 6b, 6c | the inspector made transparent and buttonless, then `Activate`/`Display` | 1 each | 1 | 1 | 1 | 1 | 1/1 |
| 6d, 6g | the same and disabled | 1 each | 0 | 0 | 1 | 0 | 0/1 |
| 6e | the hidden main window made transparent and buttonless, displayed, hidden | 1 | 1 | 1 | 1 | 0 | 0/1 |
| 6f | the same, minimised first | 1 | 1 | 1 | 1 | 0 | 0/1 |
| 8a, 8b, 8e | Outlook started as a program (minimised; hidden; minimised with Hide When Minimized) | 1 each | - | - | - | - | the trial failed: two Outlook processes for a moment after the COM attach |
| 8d | the main window minimised then displayed, Hide When Minimized on | 1 | 1 | 1 | 1 | 1 | 1/1 |
| 9a, 9b, 9c | the draft displayed (as today; transparent; minimised), then written | 1 each | 1 | 1 | 1 | 1 | 1/1 |
| 9d | the inspector shown by Windows only, without activation | 1 | 0 | 0 | 1 | 1 | 0/1 |

What the table rests on:

- **The "Message" form page gives the editor of a window-less, never-promoted Outlook, and nothing is drawn.**
  2a, 2b, 2c and 1b had the editor in 20 of 20 fresh window-less Outlooks, the draft's own document every time,
  read in 33-57 ms after the form page, the whole first draft - open, inspector, form page, read, write, close - in
  423-1002 ms (median 503). No Outlook window was shown (0 show events) and nothing of Outlook was drawn: the only
  pictures that changed were the person's own window and its shadow ring, when it lost the foreground. Without the
  form page (C0) the editor was refused 5 of 5 (`0x80004005`), as Q149's L2 measured: L2 read without the form
  page (`T2/LiveQ149WindowlessComposeTests`, `FetchOnly`), and no earlier cell read with it in a window-less Outlook
  before a promotion.
- **That first load of Word asks for the foreground.** Outlook's hidden inspector frame and hidden main window are
  announced as the foreground three times within about 100 ms of the read. Under the lock run out the person's
  window lost the foreground for 188-380 ms (2a, 2b, 2c, 1b: 12 of 12; 4a: 700-910 ms, 3 of 3); under the machine's
  lock, 0 of 10. The request belongs to the first load of Word in an Outlook process, whichever draft makes it:
  where the first draft's editor was refused, the later draft - OutlookAI's direct route, form page and read - had
  the editor 55 of 55 and lost the foreground 35 of 35 under the lock run out (205-1025 ms), 0 of 20 under the
  machine's. Where Word was loaded already, the later draft lost nothing (0 of 37), except after a draft had
  been displayed to the user and closed (9a-9c: 3 of 3, 477-525 ms). Keys typed while it lasts go to the hidden
  window.
- **Showing anything of Outlook's, by Outlook's own `Display`/`Activate`, unlocks the editor and draws** (C1, C2,
  5b/5c/5e/5f, 6a-6c, 8d, 9a-9c): Outlook takes `WS_EX_LAYERED` off the inspector when it activates it (6a: the
  extended style went from `0x080801A0` with alpha 0 to `0x080001A0`), so a transparent inspector is drawn opaque
  (`frames/6a-1-00870.jpg`). The main window keeps it: 6e and 6f drew nothing and kept the person's
  foreground in D1 (most likely WS_EX_NOACTIVATE refusing the activation Windows still announces; not proven).
- **A window shown by Windows alone unlocks nothing** (9d, and Q149's W4/W5): the inspector shown by
  `SW_SHOWNOACTIVATE` stands as a dead window - its body shows the old text, no Word, no add-in pane, greyed title
  buttons (`frames/9d-1-standing.jpg`).
- **4b crashes Outlook** (5 of 5): activation messages sent to Word's own hidden windows inside Outlook end
  OUTLOOK.EXE (`RPC_S_SERVER_UNAVAILABLE` for the client; 4 WER reports in D2's run).
- **8b**: an Outlook started as a program with `SW_HIDE` showed its main window on the screen anyway (156,156
  768x519 after 4 s): Outlook ignores the hidden start.

### The minimised and the unseeable ways, Office LTSC 2024, guest `OutlookAI-Unindexed`

D3, commit `30f4d17a` (the film before the changed areas; a desk change wholly inside the box around the person's
window is its shadow ring, which changes with the foreground, and is counted apart by the reader). Four trials each,
the two regimes in turn. Table by `.work/223/table-runs.ps1`; per-trial rows in `results/run-20261221-084327-D3.tsv`.

| way | what | n | editor had | the mail's own | later drafts direct | Outlook drew on the desk | the taskbar changed | the person lost the foreground: run out / machine | way, ms (median) | memory more, MB |
|---|---|---|---|---|---|---|---|---|---|---|
| C1 | today's promotion (park, `Activate()`, hide) | 4 | 4 | 4 | 4 | 2 (and 1 ring only) | 4 | 2/2 (1125, 1629 ms), 0/2 | 845 | 36 |
| C2 | `Activate()` where Outlook puts it, hidden after the read | 4 | 4 | 4 | 4 | 4 | 4 | 2/2, 0/2 | 752 | 36 |
| 5a | the inspector's `WindowState` minimised, nothing displayed | 4 | 0 | 0 | 4 | 0 | 0 | 0/2, 0/2 | 1671 | 20 |
| 5b | the inspector minimised, then `Display` | 4 | 4 | 4 | 4 | 4 | 4 | 2/2, 0/2 | 777 | 36 |
| 5c | the inspector minimised, then `Activate` | 4 | 4 | 4 | 4 | 4 | 4 | 2/2, 0/2 | 810 | 36 |
| 5d | the hidden main window's `WindowState` minimised, nothing displayed | 4 | 0 | 0 | 4 | 0 | 0 | 0/2, 0/2 | 1683 | 21 |
| 5e | the main window minimised, then displayed and left there | 4 | 4 | 4 | 4 | 4 | 4 | 2/2, 0/2 | 286 | 29 |
| 5f | the main window minimised, then activated and left there | 4 | 4 | 4 | 4 | 4 | 4 | 2/2, 0/2 | 316 | 29 |
| 6a | the inspector transparent and buttonless, `Activate`, hidden | 4 | 4 | 4 | 4 | 4 | 2 | 2/2, 0/2 | 845 | 36 |
| 6b | the same with `Display` | 4 | 4 | 4 | 4 | 4 | 2 | 2/2, 0/2 | 876 | 36 |
| 6c | the same, minimised first | 4 | 4 | 4 | 4 | 4 | 2 | 2/2, 0/2 | 843 | 36 |
| 6d | the inspector transparent, buttonless and disabled, `Activate` | 4 | 0 | 0 | 4 | 0 | 0 | 0/2, 0/2 | 1701 | 23 |
| 6e | the hidden main window transparent and buttonless, displayed, hidden | 4 | 4 | 4 | 4 | 0 | 0 | 0/2, 0/2 | 360 | 26 |
| 6f | the same, minimised first | 4 | 4 | 4 | 4 | 0 (1 ring only) | 1 | 1/2 (885 ms), 0/2 | 353 | 28 |
| 6g | the inspector transparent, buttonless, disabled and minimised, `Display` | 4 | 0 | 0 | 4 | 0 | 0 | 0/2, 0/2 | 1732 | 23 |

- **Minimising does not hide anything** (5b, 5c, 5e, 5f: 16 of 16 drew on the desk and changed the taskbar, and
  the person lost the foreground 8 of 8 under the lock run out). Minimised without a `Display` or `Activate`, the
  editor stays refused (5a, 5d: 8 of 8).
- **The inspector cannot be made unseeable from outside**: Outlook draws it opaque when it activates it (6a-6c: 12
  of 12 drew on the desk), and a disabled inspector hands out no editor (6d, 6g: 8 of 8 refused).
- **The main window can: 6e had the editor 4 of 4, drew nothing on the desk or the taskbar, and the person kept the
  foreground 4 of 4, also under the lock run out (2 of 2)** - where the form page's read alone (2a) loses it for
  about 200-400 ms. Minimised first (6f) it lost the foreground once of two under the lock run out (885 ms, not
  given back) and changed the taskbar in that trial. 6e touches the window the person opens Outlook into, and its
  styles must be put back: S1, S3 and S9 measure it at length, the person opening Outlook during and after, and
  the server dying in between.
- **The place Outlook keeps for its next message window is written off-screen by today's promotion and by nothing
  else.** Every trial's first reading of `Message\Frame` stood at "show 1 at -32000,-32000 768x519" (the guest's
  state when the run began, as in D4). Closing the trial's inspectors - shown or never shown - wrote an on-screen
  cascade place back in every way but one (56 of 56 trials: 25,25 in 24, then 26,26, 52,52, 78,78, 104,104 or
  156,156); C1, today's
  promotion, left it at -32000,-32000 in 4 of 4. `Office Explorer\Frame` was rewritten in every trial with the same
  place it held.
- The old film missed pictures in most trials where Outlook drew (C1, C2, 5b, 5c, 5e, 5f: 4 of 4; 6a-6c: 7 of 12;
  6f: 1 of 4); none where nothing was drawn. A missed picture does not undo a drawn one.

### Way 7: inside Outlook, through the add-in, Office LTSC 2024, guest `OutlookAI-Unindexed3`

D5: OutlookAI's add-in of this branch, installed by the runner (`-WithAddIn`), does the trial's first draft inside
Outlook's own process on its own thread - it opens the draft's inspector, adds the "Message" form page, does what
the way says, reads the editor, writes and closes. Every variant adds the form page first, so 7a is 2a done from
inside. Four trials each, the two regimes in turn.

| way | what | n | editor had | the mail's own | later drafts direct | Outlook drew on the desk | Outlook drew on the taskbar | the person lost the foreground: run out / machine | add-in's part, ms (median) | memory more, MB |
|---|---|---|---|---|---|---|---|---|---|---|
| 7a | the form page and the read, nothing activated | 4 | 4 | 4 | 4 | 0 | 0 | 2/2, 0/2 | 633 | 30 |
| 7b | `Activate()`, the control | 4 | 4 | 4 | 4 | 4 | 4 | 2/2, 0/2 | 845 | 40 |
| 7c | `Activate()`, every activation refused by a hook | 4 | 4 | 4 | 4 | 4 | 4 | 2/2, 0/2 | 816 | 40 |
| 7d | `Activate()` with the window cloaked | 4 | 4 | 4 | 4 | 0 | 4 | 2/2, 0/2 | 769 | 39 |
| 7e | `Activate()` cloaked and without a taskbar button | 4 | 4 | 4 | 4 | 0 | 0 | 2/2, 0/2 | 776 | 39 |
| 7f | the same, activation refused by a hook | 4 | 4 | 4 | 4 | 0 | 0 | 2/2, 0/2 | 742 | 39 |
| 7g | `Activate()` with every show of the window stripped | 4 | 4 | 4 | 4 | 0 | 0 | 2/2, 0/2 | 714 | 34 |
| 7h | the same, activation refused by a hook | 4 | 4 | 4 | 4 | 0 | 0 | 2/2, 0/2 | 694 | 34 |
| 7i | `Display()` cloaked and without a taskbar button | 4 | 4 | 4 | 4 | 0 | 0 | 2/2, 0/2 | 769 | 40 |
| 7j | the same, activation refused by a hook | 4 | 4 | 4 | 4 | 0 | 0 | 2/2, 0/2 | 731 | 40 |

- **Inside Outlook every variant had the editor, 40 of 40**, the draft's own, the edit stored, and the later draft
  direct. Run passed, no crash, the mailbox proven clean.
- **Cloaked and buttonless, or with the show stripped, Outlook's activation draws nothing** (7e-7j: no change on
  the desk or the taskbar but the person's shadow ring). A cloaked window that keeps its taskbar button still draws
  the button (7d, 4 of 4).
- **None of them kept the keyboard where the lock has run out: 20 of 20 lost it, 364-1014 ms; 0 of 20 under the
  machine's lock.** The hook refused nothing (the add-in's log: "activations refused 0"), because it was put in
  after the form page, and the form page's load of Word is what asks for the foreground: Outlook's hidden windows
  are announced as the foreground 270-360 ms into the add-in's part, while the form page is being added. Commit
  `955cccaa` puts the hook in before the form page; D6 measures that (7k).
- The film of 7b-7d missed pictures (4 of 4 trials), the old film without changed areas; 7a and 7e-7j missed none.

### A normal Outlook, and the user's own window, Office LTSC 2024, guest `OutlookAI-Unindexed`

D4, commit `30f4d17a` (the film before the ring zone and the changed areas: a desk change there includes the
person's window losing the foreground). Four trials each, the two regimes in turn.

| way | what | n | editor had | later drafts direct | Outlook drew | the person lost the foreground: run out / machine | way, ms (median) | memory more, MB |
|---|---|---|---|---|---|---|---|---|
| 8a, 8b, 8e | Outlook started as a program (minimised; hidden; minimised with Hide When Minimized) | 4 each | - | - | - | every trial failed on the attach (two OUTLOOK.EXE for a moment), as in D1; S7 tries them again | - | - |
| 8d | the main window minimised, then displayed, Hide When Minimized on | 4 | 4 | 4 | 4 | 2/2, 0/2 | 361 | 30 |
| 9a | the draft displayed as today, then written | 4 | 4 | 4 | 4 | 2/2, 0/2 | 2517 | 38 |
| 9b | displayed transparent, written, made visible | 4 | 4 | 4 | 4 | 2/2, 0/2 | 2313 | 38 |
| 9c | displayed minimised, written, restored without activation | 4 | 4 | 4 | 4 | 2/2, 0/2 | 2353 | 39 |
| 9d | never displayed, shown by Windows without activation | 4 | 0 | 4 | 4 | 0/2, 0/2 | 3529 | 32 |

- **The draft's own window takes the keyboard where the lock has run out**, whichever way it is shown (9a-9c, 6 of
  6, 1.7-2.8 s until the trial closed the window), and not under the machine's lock (0 of 6): there it opens
  without the keyboard. 8d's main window took the foreground and kept it (603 and 1062 ms until the record, never
  given back).
- **Shown by Windows alone, the inspector stays dead** (9d, 4 of 4: the editor refused, `0x80004005`).
- **The place Outlook keeps for its next message window stood off-screen on the guest before the run began**:
  `Message\Frame` read "show 1 at -32000,-32000 768x519" at the run's first reading - what the product's promotion
  leaves when Outlook closes a parked inspector. A draft displayed afterwards still opened on screen, at 25,25
  (9a-9c, 12 of 12), so Outlook does not open a new window at an off-screen place it kept; each displayed window
  wrote its own place back (25,25) when it closed, which the trials then reset. So the window the owner finds
  off-screen is most likely not a new window opened at a kept place but a parked frame itself, displayed where
  the promotion left it, as the draft-window agent's notes say ("a window that reuses a hidden frame opens where
  that frame stands"). S14 measures that with the product's own code.
- **Starting Outlook minimised makes it remember "minimised" for its main window** (8a and 8e, 8 of 8:
  `Office Explorer\Frame` went from show 3, maximised, to show 2, minimised; 8b's hidden start changed nothing).
  Whether the person's next Outlook then opens minimised was not measured; the trials put the first reading back.

### The survivors in full, Office LTSC 2024, guest `OutlookAI-Indexed`

B1, commit `075fbc0f` (the film with the ring zone and the changed areas). S1: 21 fresh window-less Outlooks for each
survivor, three regimes in turn - the lock at 0, the guest's own lock, the person typing under a 200 s lock. S0:
the film's proof (above) and today's promotion six times in turn. S6: the draft's window after an unseen read, six
times each. Per-trial rows in `results/run-20261221-094407-B1.tsv`.

| way | what | n | editor had | the mail's own | later drafts direct | edit stored: first draft, later | Outlook's pixels on the desk or the taskbar | changed areas outside the person's window | the person lost the foreground: lock 0 / guest's lock / typing under a 200 s lock | way, ms: median (range) | memory more, MB (median) |
|---|---|---|---|---|---|---|---|---|---|---|---|
| 2a | the "Message" form page added before the read | 21 | 21 | 21 | 21 | 21/21, 21/21 | 0 | none but the person's own shadow, in the 7 trials it lost the foreground | 7/7 (206-647 ms, once 4052 ms; given back by itself 7 of 7), 0/7, 0/7 | 412 (383-5074) | 26 |
| 6e | the hidden main window transparent and buttonless, displayed, hidden | 21 | 21 | 21 | 21 | not edited, 21/21 | 0 | the transparent main window's area, 21 of 21, as the alpha-0 control | 0/7, 0/7, 0/7 | 322 (306-4238) | 29 |
| 6f | the same, minimised first | 21 | 21 | 21 | 21 | not edited, 21/21 | 0 | the same, 21 of 21 | 0/7, 0/7, 0/7 | 340 (306-1093) | 29 |
| C1 | today's promotion | 6 | 6 | 6 | 6 | not edited, 6/6 | the taskbar 6 of 6, the desk once | 6 of 6 | 2/2 (1143, 1158 ms; not given back: the foreground stayed on Outlook's hidden window at -32000,-32000), 0/2, 0/2 | 884 (754-933) | 37 |
| 9e | 6e, the draft written, then its window shown by Windows without activation | 6 | 6 | 6 | 6 | **0/6**, 6/6 | 6 of 6 (the window) | 6 of 6 | 0/2, 0/2, 0/2 | 2247 (2211-3922) | 36 |
| 9f | 2a, the draft written, then its window shown by Windows without activation | 6 | 6 | 6 | 6 | 6/6, 6/6 | 6 of 6 (the window) | 6 of 6 | 2/2 (2059, 2079 ms), 0/2, 0/2 | 2332 (2259-5449) | 39 |

- **The form page's read showed nothing, not even to the changed areas.** In 21 of 21 fresh Outlooks nothing was
  composed anywhere but the person's own window and shadow, and under the guest's lock or a 200 s lock with the
  person typing (14 trials) not a single changed area at all. Every edit was stored. Under the lock at 0 the person
  lost the foreground 7 of 7 to Outlook's hidden main window and hidden message window, and got it back by itself 7
  of 7, mostly within 206-647 ms; once
  after 4052 ms, in a trial whose Outlook took 5.1 s to connect (a slow moment of the guest).
- **Today's promotion keeps the foreground where it took it**: under the lock at 0 the foreground stayed on Outlook's
  parked window at -32000,-32000 (2 of 2), a window the person cannot see, so his keys go nowhere until he clicks;
  and its taskbar button was drawn in 6 of 6.
- **6e and 6f showed nothing and took nothing, 42 of 42, the lock at 0 included (14 of 14).** Their changed areas are
  the transparent main window's, which the alpha-0 control shows to be invisible. D3's one loss of 6f did not recur.
  Their first draft was not edited in S1, so whether its text is stored by the product's commit is not measured.
- **Shown by Windows alone after an unseen read, the draft's window is not the one the user knows.** After 6e (9e)
  it stood with the modern header and the new text but without the add-in's pane, and the new text was not stored
  (0 of 6: the trial commits it with `Save()` and a discarding close, which stored every edit of 9a-9c in D4); after
  the form page (9f) it stood with the old form-page look (the "To..." and "Cc..." buttons) and the add-in's pane,
  and took the foreground under the lock at 0 (2 of 2). Pictures: `frames/9e-1-standing.jpg`, `frames/9f-1-standing.jpg`
  in the run's `S6_TheUsersWindowAfterAnUnseenRead.frames.zip`.

### The survivors in full, Office LTSC 2024, guest `OutlookAI-Unindexed3`

U1, commit `075fbc0f`: S0 and S1 as on the indexed guest; S2, the form page's read and 6e after a real quiet spell
(1716-2300 s without input) under a 200 s lock; S5, the form page's read with the lock at 0 and a defence made by the
test's own process - input that moves nothing just before the way (6 trials), or the lock raised to 2147483647 for
the way and put back after it (6 trials). Per-trial rows in `results/run-20261221-094342-U1.tsv`.

| way | test | n | editor had | edit stored: first, later | Outlook's pixels on the desk or the taskbar | the person lost the foreground | way, ms: median (range) | memory more, MB (median) |
|---|---|---|---|---|---|---|---|---|
| 2a | S1 | 21 | 21 | 21/21, 21/21 | 0 | lock 0: 7/7 (205-238 ms, given back by itself 7 of 7); guest's lock 0/7; typing under a 200 s lock 0/7 | 451 (384-1734), S1, S2 and S5 together | 26 |
| 6e | S1 | 21 | 21 | not edited, 21/21 | 1 (the taskbar, the trial it lost the foreground) | lock 0: 1/7 (682 ms, not given back: the foreground stayed on Outlook's main window, hidden again); 0/7; 0/7 | 341 (307-1021) | 28 |
| 6f | S1 | 21 | 21 | not edited, 21/21 | 1 (the same) | lock 0: 1/7 (652 ms, not given back); 0/7; 0/7 | 357 (307-733) | 29 |
| C1 | S0 | 6 | 6 | not edited, 6/6 | 6 of 6 | lock 0: 2/2 (1177, 1350 ms, not given back); 0/2; 0/2 | 889 (811-1133) | 36 |
| 2a | S2, quiet spell | 2 | 2 | 2/2, 2/2 | 0 (and no changed area) | 0/2 | | |
| 6e | S2, quiet spell | 2 | 2 | not edited, 2/2 | 0 | 0/2 | | |
| 2a | S5, input that moves nothing, lock 0 | 6 | 6 | 6/6, 6/6 | 0 | 6/6 (206-237 ms, given back 6 of 6) | | |
| 2a | S5, lock raised for the way, lock 0 before | 6 | 6 | 6/6, 6/6 | 0 | 6/6 (206-365 ms, given back 6 of 6), with the lock reading 2147483647 during the way | | |

- **The same as on the indexed guest for the form page's read**: 21 of 21 had the editor and stored the edit, nothing
  of Outlook's was in the pixels, and the foreground was lost only with the lock at 0, 7 of 7 for 205-238 ms, and
  given back by itself 7 of 7.
- **6e and 6f are not a sure guard of the keyboard**: with the lock at 0, each lost the foreground once in 7 on this
  guest, to Outlook's own main window while it was displayed (the event "foreground" 1 ms after its show), and the
  person did not get it back after the window was hidden again. Over all runs, 6e lost it 1 of 17 times with the lock
  at 0 and 6f 2 of 17; when they lose it, it stays lost, where the form page's read gives it back.
- **A lock that runs out by itself did not let Outlook take the foreground** (S2: 0 of 4, after 28-38 minutes
  without input under a 200 s lock), where a lock set to 0 before Outlook started let it take it every time. And
  raising the lock to 2147483647 a few seconds before the way did not stop it (S5: 6 of 6 lost), though the lock read
  2147483647 during the way. So what lets Outlook's first load of Word take the foreground is the lock standing at 0
  when Outlook starts, or some right Windows hands out while it stands at 0, not the lock's value at the moment of
  the request (an inference from these trials; Windows' rule is not documented). The touch could not help here: under
  a lock of 0 input protects nothing. S5's defences came from the process that owns the person's window; S11 makes
  them from a process that never had the foreground.

### Inside Outlook with the hook first, and the person in his own Outlook, Office LTSC 2024, guest `OutlookAI-Indexed`

U3, commit `955cccaa` with its add-in installed by the runner. D6: the form page's read inside Outlook (7a), and the
same with the add-in's hook refusing every activation in Outlook's process from before the form page is added (7k),
six fresh Outlooks each, the lock at 0 and the guest's own lock in turn. S10: the form page's read from outside
(2a) while the person works in his own Outlook main window, opened before the way as its Start-menu or taskbar icon
opens it (OUTLOOK.EXE through the shell, no arguments) and holding the foreground; a 10 ms poll says where the
foreground goes. Per-trial rows in
`results/run-20261221-100140-U3.tsv`.

| way | what | n | editor had | edit stored: first, later | Outlook's pixels on the desk or the taskbar | the foreground | add-in's part or way, ms (median; range) | memory more, MB |
|---|---|---|---|---|---|---|---|---|
| 7a | inside Outlook: the form page and the read, nothing activated | 6 | 6 | 6/6, 6/6 | 0 | the person lost it with the lock at 0, 3/3 (459-863 ms), given back by itself 3/3; 0/3 under the guest's lock | 757 (594-1534) | 29-31 |
| 7k | the same, every activation refused by a hook put in before the form page | 6 | **0** (refused `0x86204005` after the hook refused 2-3 activations of Outlook's own windows) | not edited, 6/6 | 0 | the person lost it with the lock at 0, 3/3 (159-317 ms, to no window at all), given back 3/3; 0/3 | 435 (400-1626) | 23-25 |
| 2a | from outside, the person in his own Outlook window | 6 | 6 | 6/6, 6/6 | his own window (opened by him) | moved from his Outlook window to Outlook's hidden message window and back by itself, 6 of 6, under either lock: away 190-509 ms on the first draft, 95-111 ms on the later one | 467 (409-1162) | 40-42, his own window open |

- **The add-in's hook breaks the read and does not save the keyboard**: refusing Outlook's activations while the form
  page loads Word leaves the editor refused (6 of 6), and under the lock at 0 Windows still takes the foreground from
  the person, to no window at all, for 159-317 ms. Without the hook, the read inside Outlook behaves as from outside
  (7a: editor 6 of 6, nothing drawn, the foreground lost and given back under the lock at 0), and takes longer.
- **While the person works in his own Outlook, the first load of Word moves his keyboard to a hidden Outlook window
  for about 0.2-0.5 s, under any lock** (6 of 6), and gives it back to his Outlook window by itself. Outlook then
  holds the foreground, so Windows' lock does not apply to its own windows. The later draft, with Word loaded, moved
  it too, for 95-111 ms (6 of 6). Today's product reads the editor this way whenever Outlook shows a window, so this
  most likely happens today too, at every draft made while he works in Outlook. Whether keys typed in that moment
  land in the draft was not measured here; U5's S15 measured it: they land in its To line.

### A dead server's leftovers, no add-in, a normal Outlook and two servers, Office LTSC 2024, guest `OutlookAI-Unindexed`

U2, commit `075fbc0f`, the tests in the order they ran: S9, the main window left transparent and buttonless as a server
that died in 6e would leave it, and the person opening Outlook from its icon right after the way; S6 again, on this
guest; S8, the survivors with OutlookAI's add-in switched off (`LoadBehavior` 0 for the trial); S7, way 8 again;
S4, two servers at once; S3, the person opening Outlook. The lock at 0 and the guest's own lock in turn, S6 with
typing under a 200 s lock as the third. Per-trial rows in `results/run-20261221-094428-U2.tsv`.

| test | way | n | editor had | edit stored: first, later | Outlook's pixels on the desk or the taskbar | the person lost the foreground | way, ms (median) | memory more, MB (median) |
|---|---|---|---|---|---|---|---|---|
| S9, a dead server's leftovers | 6x | 4 | 4 | not edited, 4/4 | none during the way; afterwards the window the person opened | 0/4 | 274 | 29 |
| S6 | 9e | 6 | 6 | **0/6**, 6/6 | the shown window, 6 of 6 | 0/6 | 2196 | 36 |
| S6 | 9f | 6 | 6 | 6/6, 6/6 | the shown window, 6 of 6 | lock 0: 2/2 (2030, 2093 ms, until the trial closed the window); 0/4 | 2318 | 39 |
| S8, no add-in | 2a | 4 | 4 | 4/4, 4/4 | 0 | lock 0: 2/2 (158 ms, given back by itself 2 of 2); guest's lock 0/2 | 382 | 24 |
| S8, no add-in | 6e | 4 | 4 | not edited, 4/4 | 0 | 0/4 | 336 | 30 |
| S8, no add-in | 6f | 4 | 4 | not edited, 4/4 | 0 | 0/4 | 372 | 30 |
| S7, Outlook started as a program, minimised | 8a | 4 | 4 | not edited, 4/4 | the start: the taskbar, 4 of 4; the way: 0 | the start: 4/4, under either lock, still away 5157-5205 ms after the start was asked for; the way: 0/4 | 263 | 21 |
| S7, hidden | 8b | 4 | 4 | not edited, 4/4 | the start: Outlook's main window, maximised on the desk, and the taskbar, 4 of 4; the way: the taskbar, 3 of 4 | the start: 4/4, still away 5189-5569 ms after it; the way: 0/4 | 262 | 20 |
| S7, minimised, Hide When Minimized on | 8e | 4 | 4 | not edited, 4/4 | the start: the taskbar, 4 of 4; the way: 0 | the start: 4/4, still away 5177-5279 ms after it; the way: 0/4 | 300 | 20 |
| S4, two servers | 2a | 4 | the first server 1 of 1; the second 0 of 1 | - | - | the first server's trial: lock 0, 1/1 (317 ms) | - | - |
| S3, the person opening Outlook | 2a, 6e, 6f | 9 | none ran | - | - | - | - | - |

- **A dead server's leftovers do not reach the person's own window** (S9, 4 of 4): when he opened Outlook from its
  icon, he got a new main window, normal, maximised on screen and holding the foreground, in 314-343 ms; the
  transparent, buttonless main window stayed as it was, unseen and without a taskbar button, until the trial put its
  look back. What a click on Outlook's icon in the notification area does to such a window was not tried (the
  trials open Outlook as its Start-menu or taskbar icon does).
- **On this guest, S6 says the same as on the indexed one**: the window Windows shows without activation after 6e
  loses the first draft's edit (0 of 6 stored), and after the form page it keeps it (6 of 6) and takes the foreground
  where the lock is at 0 (2 of 2).
- **Without the add-in, the survivors behave as with it** (S8): the editor 12 of 12, every edit stored, nothing drawn,
  and the form page's read took the foreground with the lock at 0 and gave it back by itself (2 of 2, 158 ms).
  Outlook's own private memory stood at 46 MB at the start without the add-in and at about 90 MB with it.
- **A normal Outlook started as a program takes the keyboard at its start and keeps it**, minimised (8a, 8e) or
  hidden (8b), under the lock at 0 and under the guest's lock alike, 12 of 12, and shows a taskbar button; the start
  that asks for a hidden window came up maximised on the desk (8b, 4 of 4). In every one of the 12, the 10 ms poll
  saw the foreground go to Outlook's own main window 1.65-2.11 s after the start was asked for, then to its splash
  screen, then to its main window again - minimised at -32000,-32000 in 8a and 8e, maximised in 8b - and the person
  did not have it back when the start was recorded, 5.2-5.6 s after it was asked for; the trial then took it back. The
  ranges in the table are that whole stretch, not a time after which the keyboard came back. Apart from S10, where
  Outlook itself held the foreground, these are the only trials of all the runs where anything took the foreground
  under the guest's lock, which never runs out. The read itself then showed nothing in 8a and 8e. So way 8 fails on
  its start, not on its read. The starter was a process that never held the foreground, but the person's window and
  the starter both descend from the test's own process, which may hand on its right to the foreground; that is not
  proven either way.
- **Two servers at once broke the first trial, and its leftover stopped the rest of S4 and all of S3.** In S4's first
  trial both servers opened their draft's inspector at the same moment; the second server's call was refused after 399
  ms with `0x80004005`, "The text formatting command is not available. It may not be installed correctly. Install
  Microsoft Outlook again.", at `GetInspector` or at the look-up of the new inspector's window right after it: the
  record holds no step after those two. The refused call left an inspector open without an item, which the trial's
  clean-up could not close (it read the item's subject of a null item). That inspector kept the Outlook from ending,
  and the stop before every later trial refused to end an Outlook that holds an open inspector, as it must. The first
  server's read went through (the editor had, the foreground taken for 317 ms with the lock at 0). S4 and S3 run
  again in U5, with that clean-up fixed, and with a control: two servers at the same moment once Word is loaded. One
  trial says only that a second server's draft can fail while the first server's read loads Word; whether it fails
  at other moments too, the control says.

### The product's own code, typing at lock 0, the starter's defences, Office LTSC 2024, guest `OutlookAI-Unindexed`

U4, commit `6979e296`. S13: the product's own first draft of an Outlook start, as an agent makes it - a new mail as
text (then `update_draft`), a new mail as HTML, a reply and a forward, each with the test signature and its picture,
display off - twice of each kind by each route in turn, each in a fresh window-less Outlook: today's, where the shipped
code promotes, and without a promotion, where the registry record says this Outlook was promoted already, so the
shipped code reads the editor directly, the form page first - 2a in the product's own code. The drafts were then
compared kind by kind in a windowed Outlook. S14: the same first draft of a text mail with display on, the tools'
default, four times by each route. S12: the person typing with the lock at 0. S11: the two defences of S5 made by the
starter, a process that never held the foreground. The lock at 0 and the guest's own in turn unless named. Per-trial
rows in `results/run-20261221-102829-U4.tsv`; the compare's summary line in the run's console.

| test | way or route | n | the text placed by Word | Outlook's pixels on the desk or the taskbar | the person lost the foreground | the draft call, ms (median) | memory more, MB (median) |
|---|---|---|---|---|---|---|---|
| S13 | without a promotion | 8 | 8 (promoted 0) | 0 (changed areas: only the person's shadow, in the 4 trials with the lock at 0) | lock 0: 4/4 (331-411 ms, given back by itself 4/4); guest's lock 0/4 | 19301 (19154-19537) | 42 |
| S13 | today's | 8 | 8 (promoted 8) | the taskbar 8 of 8, the desk 4 of 8 | lock 0: 4/4 (1316-2346 ms, not given back); guest's lock 0/4 | 19759 (19576-21520) | 54 |
| S14, display on | without a promotion | 4 | 4 | the draft's window on the screen, 4 of 4, and its taskbar button | lock 0: 2/2, to the draft's window (still there when recorded, 2.7-3.1 s); guest's lock 0/2 | 20024 (19987-21218) | 56 |
| S14, display on | today's | 4 | 4 (promoted 4) | the taskbar button 4 of 4; the draft's window on no monitor, 0 of 4 | lock 0: 2/2, to the draft's window off the screen (still there when recorded, 3.1-3.2 s); guest's lock 0/2 | 20458 (20118-20782) | 56 |
| S12, lock 0, the person typing | 2a | 4 | editor 4 | 0 | 0/4; 156 of 156 keys reached the person | way 397 | |
| S12, lock 0, the person typing | 6e | 4 | editor 4 | the taskbar once | 1/4 (666 ms, not given back; 15 of 56 keys went into Outlook's main window) | way 326 | |
| S11, the quiet spell (215-1699 s) and the starter's input that moves nothing | 2a | 4 | editor 4 | 0 | 0/4 | way 451 | |
| S11, lock 0, raised to 2147483647 by the starter for the way and put back | 2a | 4 | editor 4 | 0 | 4/4 (190-613 ms, given back by itself 4/4) | way 478 | |

- **The shipped code reads the editor of a window-less Outlook without its promotion, for every kind of draft**
  (S13, 8 of 8): Word placed the text every time, nothing of Outlook's was in the pixels, and the changed areas named
  only the person's window and its shadow, in the trials it lost the foreground; under the guest's lock there was no
  changed area at all. Today's promotion drew the taskbar button 8 of 8 and the window on the desk 4 of 8: its window
  events show the inspector shown at 25,25 on the screen for 54-156 ms before it is moved to -32000,-32000 and
  hidden, in all 12 of today's trials of S13 and S14. With the lock at 0, both routes took the foreground 4 of 4;
  without a promotion it came back by itself within 331-411 ms, with today's it did not come back. The draft call
  took about 19.2-21.5 s on both routes because
  the product waits until Outlook is 20 s old before it opens the mailbox; the medians differ by 458 ms, which is
  what the promotion costs over the form page's read. `update_draft` after the text mail went through Word on both
  routes (298-318 ms without a promotion, 276-879 ms today).
- **The drafts are the same as today's, but for the reply's stylesheet.** Compared kind by kind: the stylesheet the
  same for the new mails and the forward (2 of 2 each), the body inside `WordSection1`, the signature with its
  picture, the message class, the body above the quoted original and Word's layout of every paragraph the same in
  every pair. The reply's stylesheet differed in both pairs (0 of 2): today's reply carries 188 characters more in its
  head, the same in both pairs (`WordSection1` first at character 36911 against 36723; each route's stylesheet hash
  the same in both of its pairs), and Word lays out both replies alike. Which rules those are, the run did not keep;
  U6 keeps them, and sends a pair of each kind to see what a recipient gets.
- **Today's displayed first draft opens off the screen: the owner's report, reproduced with the shipped code** (S14,
  4 of 4). The window Outlook displays for the draft is the frame the promotion parked: it stands at -32000,-32000, on
  no monitor, and only its taskbar button is drawn (`s14-new-text-today-1-shown.jpg` in the run's
  `S14_TheProductsFirstDraftShown.frames.zip`: a bare desk and the button). With the lock at 0 that window also took
  the keyboard, so keys typed then go to a window nobody can see. Without a promotion the displayed window opened on
  the screen, 4 of 4, at 26,26 or 52,52, with the normal compose look - From, To, Cc, Send, the signature and the
  add-in's pane (`s14-new-text-unseen-1-shown.jpg`), not the form page's look 9f showed - and when it closed Outlook
  wrote that place back for its next message window (`Message\Frame` from -32000,-32000 to 26,26 or 52,52); today's
  left it at -32000,-32000. Under the guest's lock both opened without the keyboard, behind the person's window, with
  the taskbar button asking for attention.
- **Typing keeps the keyboard even with the lock at 0** (S12): while the person typed, the form page's read took
  nothing (0 of 4), where without typing it took the foreground in every trial with the lock at 0 (S1, S5, S8, S11,
  S13). 6e lost it once of 4 and did not give it back, and 15 keys went into Outlook's main window.
- **The starter's defences do not help** (S11): after a real quiet spell nothing was lost with the starter's touch
  (0 of 4), as S2 found without it; with the lock at 0, the starter raising the lock for the way did not stop the loss
  (4 of 4), as S5 found from the test's own process. The starter's changes of the lock succeeded (error 0) also while
  the lock stood at 2147483647; Windows documents that only a thread that may change the foreground window can make
  that change, so the starter most likely holds a right handed on from the test's process that started it (an
  inference, not proven), which fits S7's start.

### The person opening Outlook, typing in his own Outlook, and two servers, Office LTSC 2024, guest `OutlookAI-Unindexed`

U5, commit `bead3d5c`. S3: the survivors with the person opening Outlook as its Start-menu or taskbar icon opens it,
at three moments - before the way, after which he goes back to his own program and leaves his Outlook window open
behind it; right after the way; after the later draft - six fresh window-less Outlooks per way, the lock at 0 in the
first three and the guest's own in the last three. S15: 2a while the person types in his own Outlook window, opened
before the way and holding the foreground: a key every 40 ms from 0.4 s before the first draft until after the later
one, the lock at 0 and a 200 s lock in turn; the stored drafts are read back for the typed character in the body, the
recipients and the header lines. S4b: the control U2 asked for - two servers, each with its own client, making a
later draft at the same moment, once the first server's draft has loaded Word. S4: two servers drafting at the same
moment while the first one's draft loads Word, as in U2, with the clean-up fixed. Per-trial rows in
`results/run-20261221-131518-U5.tsv`.

| test | way | n | editor had | edit stored: first, later | Outlook's pixels on the desk or the taskbar | the person lost the foreground | way, ms (median; range) |
|---|---|---|---|---|---|---|---|
| S3, his Outlook opened before the way and left open behind his program | 2a | 2 | 2 | 2/2, 2/2 | in his own Outlook: its taskbar button from 0.22 s into the way, and the selected row of its message list right after it, 2 of 2 | 0/2, the lock at 0 in one | 414, 1476 |
| the same | 6e | 2 | 2 | not edited, 2/2 | the taskbar, 2 of 2 | 2/2, under either lock (650, 667 ms), left on Outlook's hidden message window | 370, 404 |
| the same | 6f | 2 | 2 | not edited, 2/2 | the taskbar, 2 of 2 | 2/2, under either lock (668, 668 ms), left on Outlook's hidden message window | 373, 404 |
| S3, his Outlook opened right after the way or after the later draft | 2a | 4 | 4 | 4/4, 4/4 | 0 during the way | lock 0: 2/2 (206, 222 ms, given back by itself); guest's lock 0/2 | 458 (448-494) |
| the same | 6e | 4 | 4 | not edited, 4/4 | the taskbar once | lock 0: 1/2 (652 ms, left on the hidden message window); guest's lock 0/2 | 354 (338-386) |
| the same | 6f | 4 | 4 | not edited, 4/4 | 0 | 0/4 | 354 (334-385) |
| S15, the person typing in his own Outlook | 2a | 4 | 4 | 4/4, 4/4, each with the typed character in its To line | not told apart: his window changed from the typing's start, before the draft opened | moved from his Outlook window to a hidden message window and back by itself, 4 of 4 under either lock: 190-238 ms on the first draft, 95-142 ms on the later one | 407 (405-519) |
| S4b, two servers once Word is loaded | 2a | 4 | the first draft 4; the later drafts at the same moment 4 and 4 | the second server's later 4/4; the first server's not read back | 0 | the first draft: lock 0 2/2 (631, 222 ms, given back by itself); 0/2 | 509 (480-1354) |
| S4, two servers while Word loads | 2a | 4 | both servers, 4 of 4 | the second server's 4/4; the first server's not read back | 0 | the first server's way: lock 0 2/2 (650, 427 ms, given back by itself); 0/2 | 773 (713-1783); the second server's ended 3-25 ms after it |

- **The person's own Outlook window is normal at every moment** (S3, 18 of 18): opened from its icon before the way,
  right after it or after the later draft, he got Outlook's main window maximised on the screen and holding the
  foreground, in 313-526 ms, never the window a way had used.
- **With his Outlook window open behind his program, the form page's read keeps his keyboard, and 6e and 6f take it
  under any lock.** 2a took nothing (0 of 2, the one trial with the lock at 0 included, where in a window-less Outlook
  it took the foreground every time). 6e and 6f show their window to load Word; with an Outlook window open, Windows
  let it take the foreground 4 of 4, under the guest's lock (2 of 2) as under the lock at 0, and left it on the hidden
  window after the way, so keys would go to a window nobody sees.
- **Whether a draft changes his Outlook window while it stands open behind his program, the film cannot say.** Its
  taskbar button changed about 0.2 s into every film that began moments after the trial had taken the foreground
  back from his newly opened window - 2a's first draft when he had opened it before (2 of 2), the later draft of
  every way when he had opened it right after the first (6 of 6) - and the selected row of its message list was
  repainted, which also happens when his window goes from active to inactive; so these may be Windows catching up
  with the trial's own step. Around 2a's first draft, Outlook's own window events announced its hidden message window
  and then its main window as the foreground, while the person's window kept it by its own 10 ms poll and its
  messages: Outlook most likely activated its windows inside its own process, and Windows did not give them the
  keyboard.
- **Typing in his own Outlook while a draft is made puts his keys in the draft's To line** (S15, 8 of 8 drafts). The
  poll saw the foreground move from his Outlook window to a hidden Outlook message window (768x519 at a cascade
  place) and back by itself: on the first draft for 190-238 ms, on the later draft, with Word loaded, for 95-142 ms,
  4 of 4 each, with the lock at 0 and at 200 s alike. Of the 45-46 keys typed across both drafts, 6-8 went out while
  that window had the foreground, and every stored draft, first and later, carried the typed character in its
  recipients - still one recipient, the text of the To line changed - and in its header lines; none in the body,
  which the edit replaces. The keys are lost to what he was typing and corrupt the draft's address. Today's product
  reads the editor the same way whenever Outlook shows a window, so this most likely happens with it too (not
  measured with its own code); the recipient's exact stored text was not kept. The film cannot tell what the drafts
  drew here: his window's title bar changed from the start of the typing, 0.3 s before the draft opened.
- **Two servers at the same moment went through 8 of 8** (S4, S4b). While the first server's draft loaded Word, both
  had the editor 4 of 4; the second server's way ended 3-25 ms after the first's and its read took 4-5 ms, so its
  calls waited until the first's were done; its edit was stored 4 of 4. Once Word was loaded, both servers' later
  drafts went through at the same moment, 4 of 4, the second's edit stored 4 of 4. With U2's one refusal, two
  servers drafting at the same moment while Word loads failed once in 5. The first server's way lost the foreground
  with the lock at 0 as one server alone does (2 of 2 in each test, given back by itself).

### Drafts as received, his Outlook minimised or open, Office LTSC 2024, guest `OutlookAI-Unindexed`

U6, commit `32801c78`. S16: one first draft of each kind by each route, as in S13 - a text mail, an HTML mail, a
reply and a forward, each with the test signature and its picture, display off - each in a fresh window-less Outlook
with the lock at 0; each pair compared as drafts, then both sent with the product's own send to the test mailbox
itself, and the received copies compared the same way. S17: 2a while the person's Outlook window, opened from its icon
before the way, stands minimised, the lock at 0 and the guest's own in turn. S18: the product's own first draft of a
text mail with display on, the tools' default, while the person's Outlook window, opened from its icon before the
draft, stands open behind his program (4) or minimised (4); with an Outlook window shown, the shipped code reads the
editor directly, without a promotion, so this is today's product in that state. Per-trial rows in
`results/run-20261221-135523-U6.tsv`.

| test | way or route | n | the text placed by Word | Outlook's pixels on the desk or the taskbar | the person lost the foreground | his own Outlook window | the way or the draft call, ms (median; range) |
|---|---|---|---|---|---|---|---|
| S17, his Outlook minimised | 2a | 4 | editor 4; edits stored 4/4, 4/4 | his Outlook's taskbar button from 0.25 s into the way, 4 of 4 | 0/4, the lock at 0 in 2 | still minimised after the way, 4 of 4 | way 463 (463-528) |
| S18, his Outlook open behind his program | the shipped code, display on | 4 | 4 (promoted 0) | the draft's window on the screen at 104,104 with the normal compose look, 4 of 4 | 4/4, under either lock (2 and 2), to the draft's window, still there when recorded (2.4 s) | stayed open behind | 16676 (16648-17420) |
| S18, his Outlook minimised | the shipped code, display on | 4 | 4 (promoted 0) | the same, 4 of 4 | 4/4, under either lock (2 and 2), the same | still minimised while the draft was shown, 4 of 4 | 16694 (15838-16739) |

- **The received copies are the same in body, layout and class; the signature's attachment differed in three**
  (S16, one pair of each kind). Every draft arrived, 3.8-5.1 s after its send, and each received copy's body inside
  `WordSection1`, the body above the quoted original, the message class and Word's layout of every paragraph were the
  same as its pair's. The signature's picture arrived as one hidden attachment of 3779 bytes in all four copies made
  without a promotion and in today's text mail; today's HTML mail, reply and forward each arrived with one attachment
  of 222 bytes that Outlook does not hide, so the compare counted their signature different (3 of 3). The drafts
  themselves had the same attachment on both routes, 267 bytes and hidden. The copy made without a promotion was
  always sent first and read about 5 s after it arrived, today's right after it arrived, so the order or the moment
  of reading may explain it; what those 222 bytes are, and whether today's three show the picture, the run did not
  keep. S16b sent today's first and let both settle before reading, and found the same (U9, below).
- **The stylesheet differs only by Word's proofing marks.** Today's text mail and reply carry two rules more,
  `span.SpellE` and `span.GramE`, and in the head Word's `SpellingState` and `GrammarState` set to `Clean`: marks
  Word writes once its spelling and grammar check has run over a shown draft. Apart from them the heads differ only
  by the address of the draft's own file list, which every draft has of its own. The marks went out with the mail and
  change nothing a recipient sees. They are U4's 188 characters: today's reply has `WordSection1` at character 36911
  against 36723 here as there, and today's text mail 188 characters later too here, where in U4 it had none; most
  likely they depend on whether Word's check finished while today's draft was shown.
- **His minimised Outlook stays minimised, and the form page's read takes nothing** (S17, 4 of 4): the person kept
  the foreground, also with the lock at 0 (0 of 2), where in a window-less Outlook 2a took it every time. The film
  saw his Outlook's taskbar button change from 0.25 s into the way, 4 of 4: as in S3, a film that began moments after
  the trial had taken the foreground back from his window, so possibly Windows catching up with that step.
- **The draft shown while he has Outlook open or minimised opens on the screen, and takes the keyboard** (S18, 8 of
  8): its window opened at 104,104 with the normal compose look, his Outlook window stayed where it was, minimised
  ones included, and the draft's window took the foreground under either lock and held it when recorded, 2.4 s on.
  Without an Outlook window of his (S14), the guest's lock kept the keyboard 2 of 2 and the draft opened behind his
  program. His Outlook window was opened earlier in the same trial by the trial's own process, which may have handed
  Outlook the right to take the foreground; whether Outlook keeps that right after a person has clicked or typed
  elsewhere was not measured.

### The fallback, the shown draft after real input, typing in his Outlook with the product's code, and drafts as received again, Office LTSC 2024, guest `OutlookAI-Unindexed`

U7, commit `9d6af755`, U8, commit `57c0f6ae`, and U9, commit `3ad70df1`, on `OutlookAI-Unindexed3`. S20: the
fallback the proposed change needs
where the form page's read is refused - the "Message" form page added, no read, today's promotion on the same
inspector, the edit saved as the promotion saves it, then the saved draft displayed as the product displays one -
four fresh window-less Outlooks, the lock at 0 and the guest's own in turn; a refusal itself could not be made on
Office LTSC 2024, so the read is skipped. S19: S18's control - the person opens Outlook from its icon, leaves its
window open or minimises it, goes back to his own program and gives it real input, one key and then rest or typing on
through the draft, and then the product's first draft of a text mail is shown (display on), under the guest's own
lock; two of each, with Outlook already older than the product's 20 s. S21: S15 with the product's own code - the
person types in his own Outlook window, a key every 40 ms, while the product makes a first draft and then
`update_draft`, the lock at 0 and the guest's own in turn; the stored draft's header lines and recipients are read
back. S16b: S16 again with today's draft sent first and both received copies left 15 s to settle before they are
read, each attachment's name, size, hidden flag, content id and MIME type kept.

U7 lost every trial of S19, S21 and S16b after S19's first, and S20 its first: a trial with input leaves the person's
Outlook window open, and the next trial's S7 stop stands aside for a person who was active in the last 180 s, which on
a test guest fails the trial (Q101). U8 ran those three again, each trial waiting that time out first, as the ways'
trials always did. U8's S16b then lost its received compare to a fault of the trial - it read the drafts'
attachments after sending them; U9 ran S16b once more, reading them before. Per-trial rows in
`results/run-20261221-143619-U7.tsv`, `results/run-20261221-152215-U8.tsv` and
`results/run-20261221-165019-U9.tsv`.

| test | way or route | n | the text placed by Word | what was drawn | the person lost the foreground | the way or the draft call, ms |
|---|---|---|---|---|---|---|
| S20, the fallback | the form page, then today's promotion on the same inspector, then displayed | 3 (U7; the fourth lost to the stop) | editor 3, the mail's own 3; edits stored 3/3, later 3/3 | the promotion as today; the displayed draft on the screen at 25,25 with the normal compose look and the add-in's pane, 3 of 3, in a new window: the promoted one stayed hidden at -32000,-32000 | lock 0: 1/1 (2505 ms; the displayed draft had the foreground while shown); guest's lock 0/2, the draft displayed behind his program | way 2703 (2698-2919), the promotion 487-499 |
| S19, his Outlook open, one key and rest | the shipped code, display on | 3 (U7 1, U8 2) | 3 (promoted 0) | the draft on the screen at 26,26, 3 of 3; his window stayed open behind | 0/3: the draft opened behind his program | 2606, 4133, 4422 |
| S19, his Outlook open, typing through | the same | 2 | 2 | the same, 2 of 2 | 0/2; 94 and 96 keys, every one to his program | 2509, 2631 |
| S19, his Outlook minimised, one key and rest | the same | 2 | 2 | the same, 2 of 2; his window still minimised while the draft was shown | 0/2 | 2427, 2656 |
| S19, his Outlook minimised, typing through | the same | 2 | 2 | the same, 2 of 2; still minimised | 0/2; 119 and 92 keys, every one to his program | 2433, 3794 |
| S21, the person typing in his own Outlook | the shipped code, which reads the editor directly while Outlook shows a window | 4 | 4 (promoted 0); `update_draft` through Word 4 | his window changed during the draft, 4 of 4; the film cannot say whether the draft drew anything | moved from his Outlook window to a hidden message window and back by itself, 4 of 4 under either lock: 286-860 ms on the draft, 142-415 ms on `update_draft`; 9-25 of 59-100 keys went there | draft 1175-2474, `update_draft` 351-1046 |

- **The fallback gives the editor after the form page** (S20, 3 of 3): with the page added and no read, today's
  promotion on the same inspector still had the editor, the draft's own, and both the edit and the later draft's were
  stored. The promotion took 487-499 ms. The draft displayed afterwards opened on the screen at 25,25, 3 of 3, in a
  new message window, while the promoted one stayed hidden at -32000,-32000; the product's own display after its
  promotion opened in the parked window instead (S14, 4 of 4), so whether OutlookAI's fallback would show the draft on
  or off the screen, this trial cannot say. With the lock at 0 the promotion took the foreground and the displayed
  draft had it while shown (1 of 1); under the guest's lock nothing was taken and the draft opened behind the
  person's program (2 of 2).
- **Once the person has given his own program input, the draft shown for him opens behind it, his Outlook window open
  or minimised** (S19, 9 of 9): the draft's window opened on the screen at 26,26 with the normal compose look, the
  person kept the foreground in every trial, every key he typed through the draft reached his program (92-119 of
  92-119), his open Outlook window stayed where it was and a minimised one stayed minimised (4 of 4). So S18's 8 of 8
  was most likely the trial's doing: there the trial's own process had opened his Outlook and given no input after
  it, and Windows lets a process that the foreground process started take the foreground, a right that most likely
  ends with the next input (an inference from Microsoft's rules for `SetForegroundWindow`, not measured apart). All
  under the guest's lock; with the lock at 0 a shown draft took the keyboard (S14, 2 of 2).
- **With the product's own code, keys he types in Outlook become recipients of the draft** (S21, 4 of 4): while he
  typed in his own Outlook window, the draft and then `update_draft` each moved his keyboard to a hidden message
  window and back by itself, and the keys typed in that moment went into the draft's To line, where Outlook made them
  recipients: every stored draft had three - the test mailbox between two made of the typed character, 6-16
  characters before it and 2-8 after it - and the same in its header lines; none in the body, and the revised text
  was stored 4 of 4. In S15, with the trial's copy of the route, the To line's text changed and it stayed one
  recipient. The keys are lost to what he was typing, and the draft now has two addresses nobody can receive.
- **Sent the other way round and left to settle, the received copies differ as before, in today's copies only**
  (S16b, U9, one pair of each kind). Body, message class, quoted original and Word's layout of every paragraph were
  the same in all four pairs; the stylesheet differs only by Word's proofing marks (text mail, HTML mail and reply;
  the forwards' are the same). The signature's picture arrived as one hidden attachment of 3779 bytes in all four
  copies made without a promotion and in today's text mail, and in today's HTML mail, reply and forward as one of 222
  bytes without the hidden mark: with U6, 6 of 6 today and 0 of 8 without a promotion. Its file name, content id and
  MIME type were those of its draft, and the drafts themselves held 267 bytes, hidden, on both routes. So neither the
  order of sending nor the time after arrival explains it. Both runs read the copy made without a promotion first,
  so the order of reading is not excluded. The cause is unknown, and so is whether a recipient sees a paperclip or
  misses the picture: the trial read the attachment's facts, not what the picture shows.
- **The product's own first drafts over all runs, display off**: without the promotion, 16 of 16 at lock 0 lost the
  foreground and had it back by themselves (316-475 ms, once 978 and once 1324), 0 of 4 lost it under the guest's
  lock, 0 of 20 drew anything on the desk or the taskbar. With today's promotion, 16 of 16 at lock 0 lost it and had
  not got it back when recorded (1281-2346 ms), 0 of 4 under the guest's lock; the taskbar button in 20 of 20, the
  window on the desk in the pictures of 7 of 20.

### How long a window stood on the screen, per way

From the window events in the results tables (`results/shown-ms.ps1.txt`): from Outlook's window being shown to its
being hidden or moved off the screen. The pictures of the film say apart whether anything of it was drawn.

| way | shown for, ms (median) |
|---|---|
| 1a, 1b, 2a-2c, 3a-3h, 4a, 5a, 5d, 6d, 6g, 7a, 7g, 7h, 7k, and the product without its promotion | no window shown |
| today's promotion | 60-97 (70) in the trial's copy of it, 53-156 in the product, then parked |
| `Activate()` without parking (C2) | 111-139 (127) |
| 5b, 5c, a minimised compose window shown or activated | 108-261 (about 140) |
| 5e, 5f, a minimised main window | stays |
| 6a-6c, a see-through compose window | 80-426 (about 120), drawn opaque |
| 6e, 6f, the see-through main window | 44-334 (about 55), nothing drawn |
| 7b, 7c, activated inside Outlook, plain or with every activation refused by a hook | 88-118 |
| 7d, cloaked | 84-91, its taskbar button only |
| 7e, 7f, 7i, 7j, cloaked and without a button | 70-87, nothing drawn |
| 9a-9c, the draft written in the shown window | 1644-1899, until the trial closed it |

### The form page on Office LTSC 2021, and by another name, guest `OutlookAI-Unindexed3`

The owner, 2026-12-26: *"Try it on my office version and the vm's office versions now and report back."* Office LTSC
2024 was removed from the clone and ProPlus2021Volume 16.0.14334.21116, x64, en-us, installed offline, in a checkpoint of
its own (`CP-18B-OFFICE2021`; the medium is in `Testbed/MEDIA.md`); OUTLOOK.EXE and WINWORD.EXE read 16.0.14334.21116 in
the run. The licence state could not be read after the install (OSPP.VBS printed nothing the script looks for); no
activation dialog was dismissed in the runs and every draft was made. Commit `e9ce0ff6`. V1: C0, 2a and C1 of the tables
above, each in fresh window-less Outlooks, the lock at 0, the guest's own and the person typing in turn. V2: S13, S14 and
S20 again, and 1p - the editor asked without the form page and refused, then today's promotion on the same inspector.
V4, on the clone's own Office LTSC 2024: 2a with the page asked as "Message" (2d) and as "Bericht" (2e).

| test | way or route | n | editor, the mail's own | stored: first, later | drawn on the desk / the taskbar | the person lost the foreground: lock 0 / guest's / typing | way or draft call, ms |
|---|---|---|---|---|---|---|---|
| V1, 2021 | C0, no form page | 3 | 0: `The operation failed` (0x80004005) for 1.5 s | - , 3/3 | 0 / 0 | 0/1, 0/1, 0/1 | - |
| V1, 2021 | 2a, the form page first | 24 | 24, 24 | 24/24, 24/24 | 0 / 0; no window shown | 8/8 (238-634 ms, given back 8 of 8), 0/8, 0/8 (385 of 385 keys to the person) | 587 (419-1298), read 42, later 283; 17 MB |
| V1, 2021 | C1, today's promotion | 3 | 3, 3 | - , 3/3 | 2 / 3; shown 92-120 ms | 1/1 (1302 ms, not given back), 0/1, 0/1 | 1081 (1055-1209), later 214; 21 MB |
| V2, 2021, S13 | the product without the promotion, display off, four kinds | 8 | placed by Word 8 | - | 0 / 0; no window shown | 4/4 (364-459 ms, given back 4 of 4), 0/4 | 19259 (18946-20582), the 20 s wait for a fresh Outlook in it |
| V2, 2021, S13 | the product as it was | 8 | placed by Word 8 | - | 5 / 8; shown 82-344 ms | 4/4 (1604-2490 ms, not given back), 0/4 | 20792 (19836-21075) |
| V2, 2021, S14 | the product without the promotion, display on | 4 | placed by Word 4 | - | the draft at 26,26 on the screen, 4 of 4 | the shown draft took it 2/2, 0/2 | 21438 (20227-23319) |
| V2, 2021, S14 | the product as it was, display on | 4 | placed by Word 4 | - | the draft at -32000,-32000, 4 of 4 | 2/2, 0/2 | 20711 (20451-22064) |
| V2, 2021, 1p | refused without the form page, then the promotion | 4 | refused 4; then had 4, 4 | 4/4, 4/4 | 3 / 4; shown 73-206 ms | 2/2, 0/2 | promotion 610-1561 |
| V2, 2021, S20 | the form page, no read, the promotion, displayed | 4 | 4, 4 | 4/4, 4/4 | 4 / 4; the draft then at 25,25 on the screen, 4 of 4 | 2/2, 0/2 | promotion 1028-1663 |
| V4, 2024 | 2d, the page asked as "Message" | 4 | 4, 4 | 4/4, 4/4 | 0 / 0; no window shown | 2/2 (given back), 0/2 | 573 (557-1957) |
| V4, 2024 | 2e, the page asked as "Bericht" | 4 | 4, 4 | 4/4, 4/4 | 0 / 0; no window shown | 2/2 (given back), 0/2 | 657 (616-848) |

- **Office LTSC 2021 takes the form page as 2024 does** (24 of 24, and the product's own code 12 of 12): nothing drawn,
  every edit stored, class `IPM.Note` and no form-definition property on any stored draft. Without it the read is refused,
  3 of 3 here and 4 of 4 in 1p, as in July on the owner's PC. The film's own proof (D0) did not run on 2021; on the same
  guest and in the same runs the film caught today's promotion every time (taskbar 15 of 15, desk 9 of 15). It missed no
  picture in 2a's trials. The changed areas it lists there, all with the lock at 0, are the ring of the person's own
  window as it loses the foreground.
- **The pairs match** (S13, 8 pairs): body, signature with its picture, message class, quoted original and Word's layout
  the same in all; the stylesheet differs in 3 of 8 by `span.SpellE` alone, Word's proofing mark, as on 2024.
- **The fallback works on 2021 in both halves, not as one**: after a refused read (1p, 4 of 4) and after the form page (S20,
  4 of 4). The form page's own read was never refused on either Office, so the two together were not seen.
- **The owner's off-screen draft is reproduced on his Office version** (S14, 4 of 4), with code from before `f2ecb00c`.
- **The page's name does not decide it, in an English Outlook** (V4): "Bericht", which is no page of an English mail,
  gave the editor and kept the edit as "Message" did, with one page in the collection either way. **V4 did not run in
  Dutch**: the Office display language was set to nl-nl in the registry, but Outlook said 1033, English, in all 8
  (`results/run-20261226-065435-V4-language.tsv`, with the page count, taken from the run's console: the other tables
  have no column for either; the trials' own label there still says "Outlook in Dutch"). So
  Dutch itself is not measured; that a page name foreign to the display language still works is, and it makes trouble
  there unlikely (an inference). What a draft with a page "Bericht" looks like opened was not looked at. Microsoft calls
  the argument the page's display name and gives `Add("Message")` as the way to the mail's own page.
- **Not tried on 2021**: sending and receiving, two servers at once, the person's own Outlook window open or minimised,
  typing in Outlook, an Outlook without the add-in, and the ways other than 1p, 2a, 2p, C0 and C1.

### What has changed on master since these runs

Every run here is on code from before `f2ecb00c` (stream N3, in master at `be857602`). Since then the promotion moves
no window off the screen: it hides the compose window where it showed, brings any window of Outlook's that stands on
no monitor back before each draft's editor is had, and puts every window it opens for the person on a monitor
(runbook section 4.17). So S14's draft at -32000,-32000 (4 of 4) is mended on master. The promotion itself stays, once
per window-less Outlook start, and with it the flash and the keyboard: the window now stands at its own place for as
long as the promotion lasts (about 280 ms in the one trial section 4.17 records). The route's decision is unchanged, so
2a in its place still fits; the form page together with the new bring-back step was not measured here.

Two things to know before 2a ships, both read in the code and not measured. (The first is answered by the build, which
reads every draft back.) The draft tools do not read a stored body back:
an editor handed out whose edit Outlook then does not keep would be reported as a draft written through Word, and no
fallback would run. With the form page that never happened: 79 of 79 first drafts and 79 of 79 later ones on Office LTSC
2024, 24 of 24 and 24 of 24 on Office LTSC 2021. And release
3.1.0.325 has no direct route with the form page: it promotes at every update_draft, and for a first text wherever the
plain read is refused, so what these runs call today's product is master's route of 2026-12-21, not that release.

## Runs

| run | commit | guest | tests | result |
|---|---|---|---|---|
| `20261221-080935-unindexed-5ebd29552bf0` | `5ebd2955` | OutlookAI-Unindexed | D0, D1 | suite passed; runner exit 1: Outlook crashed once (4b); mailbox proven clean |
| `20261221-082242-unindexed-f567c3e2d9a9` | `f567c3e2` | OutlookAI-Unindexed | D2 | suite passed; runner exit 1: Outlook crashed 4 times (4b); mailbox proven clean |
| `20261221-082326-unindexed-f567c3e2d9a9` | `f567c3e2`, with its add-in | OutlookAI-Unindexed3 | D5 | passed, exit 0; no crash; mailbox proven clean |
| `20261221-084327-unindexed-30f4d17af780` | `30f4d17a` | OutlookAI-Unindexed | D3 | passed, exit 0; no crash; mailbox proven clean |
| `20261221-084356-unindexed-30f4d17af780` | `30f4d17a` | OutlookAI-Unindexed | D4 | passed, exit 0; no crash; mailbox proven clean |
| `20261221-094342-unindexed-075fbc0f123c` | `075fbc0f` | OutlookAI-Unindexed3 | U1: S0, S1, S2, S5 | passed, exit 0; no crash; mailbox proven clean |
| `20261221-100140-indexed-955cccaa7808` | `955cccaa`, with its add-in | OutlookAI-Indexed | U3: D6, S10 | passed, exit 0; no crash; mailbox proven clean |
| `20261221-094407-indexed-075fbc0f123c` | `075fbc0f` | OutlookAI-Indexed | B1: S0, S1, S6 | passed, exit 0; no crash; mailbox proven clean |
| `20261221-094428-unindexed-075fbc0f123c` | `075fbc0f` | OutlookAI-Unindexed | U2: S9, S6, S8, S7, S4, S3 | 5 of 6 tests passed; S4 failed on an inspector its own first trial left open, and S3's trials could not run; runner exit 1; no crash; mailbox proven clean |
| `20261221-102829-unindexed-6979e2965fb0` | `6979e296` | OutlookAI-Unindexed | U4: S11, S12, S13, S14 | passed, exit 0; no crash; mailbox proven clean |
| `20261221-131518-unindexed-bead3d5ce1f2` | `bead3d5c` | OutlookAI-Unindexed | U5: S3, S15, S4b, S4 | passed, exit 0; no crash; mailbox proven clean |
| `20261221-135523-unindexed-32801c787bcd` | `32801c78` | OutlookAI-Unindexed | U6: S16, S17, S18 | passed, exit 0; no crash; mailbox proven clean |
| `20261221-143619-unindexed-9d6af755a94b` | `9d6af755` | OutlookAI-Unindexed | U7: S19, S21, S16b, S20 | passed, exit 0, but S19, S21 and S16b lost every trial after the first to the S7 stop's idle rule, and S20 its first; no crash; mailbox proven clean |
| `20261221-152215-unindexed-57c0f6ae8dfb` | `57c0f6ae` | OutlookAI-Unindexed | U8: S19, S21, S16b | passed, exit 0; S16b's received compare lost to the trial reading the drafts after their send; no crash; mailbox proven clean |
| `20261221-165019-unindexed-3ad70df17085` | `3ad70df1` | OutlookAI-Unindexed3 | U9: S16b | passed, exit 0; no crash; mailbox proven clean |
| `20261226-055853-unindexed-e9ce0ff64ea9` | `e9ce0ff6` | OutlookAI-Unindexed3, `CP-18B-OFFICE2021` | V1: C0, 2a, C1 on Office LTSC 2021 | passed, exit 0; no crash; mailbox proven clean |
| `20261226-062510-unindexed-e9ce0ff64ea9` | `e9ce0ff6` | OutlookAI-Unindexed3, `CP-18B-OFFICE2021` | V2: S13, S14, S20, 1p on Office LTSC 2021 | passed, exit 0; no crash; mailbox proven clean |
| `20261226-065435-unindexed-e9ce0ff64ea9` | `e9ce0ff6` | OutlookAI-Unindexed3 | V4: the page asked by two names, Office LTSC 2024 | passed, exit 0; Outlook stayed in English; no crash; mailbox proven clean |
