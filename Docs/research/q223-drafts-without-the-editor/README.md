# Q223 part B: drafts without Outlook's Word editor - the measurement

**What came of it.** Neither of the two ways below is built. On 2026-12-28 the maintainer chose what part A measured
(`../q223-word-unseen/README.md`; question 223, answer a), Outlook's own editor through the "Message" page, and that way
was taken out again the same day, because it makes mails leave as `winmail.dat`. What this part found beside its task is
put right: a reply to a plain-text mail keeps the quoted mail. "Today's product" below is OutlookAI of 2026-12-21. This
file is the measurement as it was written down then. Its test code (the `LiveQ223` and `Q223` files it names) was made
for these runs alone and is not in the repository.

**Corrected on 2026-12-28: "the same as received" holds in Outlook only.** Every draft of today's product that did not
have to activate its window carried the "Message" page, and such a mail leaves Outlook as plain text with a
`winmail.dat` (72 of 72, run `20261228-072243-indexed-98f8b8545f01`). These runs read the received mails in Outlook, which
unpacks that part and shows a whole mail. The difference in the received picture that section 5 describes, 4,345 bytes
and hidden against 788 and not hidden, was the sign of it. Somebody who does not use Outlook would have missed the
formatting, the links and the picture of today's drafts, and not of the HTML route's, which no page was added to.

**The question.** OutlookAI writes every draft through Outlook's own Word editor, in a compose window nobody is
meant to see. In an Outlook that runs without a window - the tray mode, `OUTLOOK.EXE -Embedding` - that editor is
refused until one compose window has been activated once in that Outlook, and that one activation is a flash on the
screen that can take the keyboard. Part B looks at the two ways that need no Outlook editor at all:

1. **The HTML route.** OutlookAI writes the mail's HTML itself, through the object model: no Word, no compose window.
2. **Our own Word.** OutlookAI starts WINWORD.EXE itself, hidden, through COM, and writes the draft with Word there.

The measure is the maintainer's rule from Q149: a way replaces today's only if its drafts are the same as today's,
opened in Outlook and as received. Where a difference remains, this file says what a person would see, with a
picture.

In November (Q149 stage 3, `../q149-draft-text/README.md`) the HTML route lost on that rule. Two things changed
since: a reply's text and signature go above the quoted original's header block (Q209 (a)), and text above a
signature has the "Normal" style (Q222 (a)). Those were most of the differences stage 3 found.

## The answer in short

Yes, for the drafts themselves: the HTML route is the better way, and it can take the place of today's. OutlookAI
writes the draft's HTML itself, as Word would write it, and saves it through Outlook's object model, with no editor and
no window. Two things about drafts that are *opened* for the person are not solved by it (below).

- **A saved draft shows nothing and never takes the keyboard**: 66 of 66 on Office 2024, in every state measured -
  Outlook started for the draft with no window (the tray mode), later drafts, Outlook with its window open or
  minimized, after nobody had typed for longer than Windows' foreground lock, without the add-in, and with two servers
  drafting at once. Another 47 were made while the person opened, used and closed Outlook's own window: no mail window
  showed. Today's first draft in a window-less Outlook shows a mail window on the screen (4 of 4), and today's saved
  drafts took the keyboard in 3 of 20: once with Outlook minimized, and twice, for a second each, soon after the person
  had clicked in a shown draft (2 of 2).
- **The drafts are the same as today's**, opened in Outlook and as received, in every kind of draft measured, but for
  what no person sees: the hidden code of a link, and the spacing of the empty line Outlook's own Signature menu leaves
  under a signature. In one case the route's is the better one: its reply to a plain-text mail keeps the quoted
  original, which today's drops (4 of 4). An account that writes rich text gets an HTML draft instead.
- **It is fast**: 50 to 151 ms for the first draft in a window-less Outlook under Windows' default lock, where today's
  takes 1.9 to 2.0 s; about 60 ms for later ones, where today's takes 0.4 to 1.1 s.
- **A draft opened for the person** opened on the screen 16 of 16. It took the keyboard for 0.6 s in 4 of 14, every
  time when the draft made just before it had been shown and the person had clicked in it (4 of 4), and never otherwise
  (0 of 10); today's took it
  for 2 to 3 s in 9 of 13. So the route makes this rarer and shorter, and does not end it. And in 2 of 15 the window
  had no AI pane, also after a click in it.
- **What stays and what goes**: today's lifetime pin stays, made at every draft - without it, an Outlook that runs only
  for OutlookAI ends when the person closes its last window (3 of 3), with it it lived on (9 of 9). The promotion goes, and a
  composer of about 450 lines in its prototype comes, which has to follow what Word writes as Office changes.
- **Our own Word is not a better way.** It starts hidden in 0.3 s and shows nothing by itself, but every Word document
  the person opens while it runs opens inside it, visible and in front (6 of 6), and a server that dies leaves it
  running (3 of 3). Its draft takes 1.5 s and is not quite today's: the signature's bookmark comes out over one line
  instead of four (2 of 2).
- **How sure**: measured on Office LTSC 2024 only. Office 2021, the owner's, is likely the same; the colour of links
  there is unknown (section "Office LTSC 2021").

"Today's product" is master at 5697af5d. Master at fa149072 has since changed where a draft opened for the person
stands, and nothing else that this file compares (section "Master since").

## How it ran

Every stage is a T2 live test in `McpServer/OutlookAI.McpServer.Tests/T2/LiveQ223HtmlRouteTests*.cs` on branch
`stream/w-223-b`, run on the Outlook test guests (Office LTSC 2024, 16.0.17932, Windows 10.0.26200, one 1024x768
monitor, Office's display language English, the editing language Dutch) through
`Testbed/host/Invoke-LiveTierOnGuest.ps1`, from the frozen checkpoint, writing only the test account's own tagged
drafts and mails. Each test writes what it captured as `q223-*` files into the run's results folder, which the
runner fetches into the gitignored `.work`.

The route's drafts are written the way a product would write them: `Items.Add` or `Reply()`/`ReplyAll()`/
`Forward()` with no inspector, the signature's pictures attached inline (attach method 1, a content id, hidden),
`HTMLBody` set, `Save()`. "The route's composer" below is the prototype in `T2/Q223Route.cs` (`Q223Compose`), about
450 lines: it writes the head, the text, the signature block and the update. Version 1 ran in runs 4 to 6; version 2,
with what those runs showed, in runs 8a and 8b; version 3, which gives the head Word's rules for a heading only when the
body has one, in run 9.

- **R1, the route beside today's drafts.** For each case the product makes its draft and the route makes the same
  mail its own way; both are compared on everything a person could see: Word's layout of every paragraph when the
  draft is opened (style, font, size, colour, spacing, borders, indents, language, lists, tables), the text, the
  attachments and their properties, the hidden `_MailAutoSig` and `_MailOriginal` bookmarks, and pictures. Cases:
  a new mail, a reply, a reply to all and a forward, each with plain and with HTML text, with no signature, with
  the suite's simple test signature and with a hand-built signature with a logo, a link and Word's VML picture
  markup; `update_draft`; the pair sent through the loopback mail sink and compared as received; a person opening
  and typing in each.
- **R2, our own Word.** WINWORD.EXE started through COM, hidden: windows, start time, memory, the same draft
  written with it, the user's own Word started before and beside it, and what a killed client leaves behind.
- **R3, nothing shows and the keyboard stays.** Cold starts of a window-less Outlook - started through COM, as the tray
  mode is - with the route's and the product's drafts in each, while a window of the test's own, standing in for the
  person's program, holds the foreground and receives a key every 40 ms; then the same with Outlook's main window
  open, and minimised. Drafts saved, and drafts opened for the person (`display`), closed by the person after. Run 5
  ran under the guests' own foreground lock, which never runs out; run 8 under Windows' default, 200 s, and once after
  nobody had typed for 215 s, so that lock had run out. The measure of the keyboard is a poll of the foreground window
  every 10 ms, the person's program's own activation messages, and where the keys went.
- **R4, plain text, rich text and the compose font.** A reply to a plain-text mail; the compose font changed in
  Outlook's options; Outlook's default format set to plain text and to rich text.
- **R5, a signature Word saved, changed and removed.** A signature saved by Word itself, as Outlook's own signature
  editor saves one; `update_draft` changing and removing the signature on the product's draft and on the route's;
  updates of every kind.
- **R6, a person's own changes.** A person opens the drafts, closes them unchanged, types, saves; then both ways
  update them.
- **R7, Outlook's own "Signature" menu.** The Message tab's Signature menu pressed (through the accessibility
  interface, by name) on the product's and the route's drafts, with and without a signature.
- **R8, an update while the person has the draft open.** The draft open in its window, with and without unsaved
  typing, when the update comes.
- **R10, drafts opened for the person while he types in a program of his own** - another process than the one that
  drafts, as in use - clicking back into it before each draft; under the guests' own lock and under Windows' default.
- **R11, three more states of the owner's list.** Without the add-in (its registration set not to load, for one start
  of Outlook); the person starting Outlook, as from the Start menu, while the route drafts in a window-less Outlook,
  and closing its window again, with no pin and with today's pin; and two servers drafting at once.

The signatures: the suite's simple test signature (three paragraphs, no picture); a **hand-built** signature in
the shape Outlook's editor saves (windows-1252, a style block, a logo as VML with an `<img>` fallback, a link);
and in R5 one that Word saved itself. Every signature is named `OutlookAI-McpTest-...` and removed after.

In every comparison below, "the same" means Word's layout of every paragraph, the bookmarks and the attachments
were equal, and a difference is named with the product's value first.

## Results

### 1. Nothing shows and the keyboard stays (R3, R9, R10, R11; runs 5, 8, 9 and 10)

**Under the guests' own lock (run 5).** The guests' foreground lock never runs out (2147483647 ms), so no program but
the person's can take the keyboard. Part A found that Windows 11 starts every session with that value whatever the
registry says, and read it on the owner's PC twice on 2026-12-21 (`../q223-word-unseen/README.md` on
`stream/w-223-a`); a program can lower it for the session. So this is the owner's usual state, and the product's
best case.

| | The HTML route | Today's product |
|---|---|---|
| First draft after Outlook was started for it, window-less (3 starts) | 3 of 3: no window; 90 to 399 ms | 2 of 2: a compose window shown on screen at the top left, for 130 and 187 ms; 3.8 to 3.9 s |
| Later drafts in that Outlook | 9 of 9 nothing; 74 ms median, 748 ms at most | 2 of 2 nothing; about 1.1 s |
| Outlook with its main window open | 10 of 10 nothing; 56 ms median | 4 of 4 no window shown; 0.4 to 1.1 s |
| A displayed draft, closed by the person, with no lifetime pin | Outlook ENDED with it (1 of 1) | not measured (the product pins) |

In every one of those drafts, of both ways, the person's program kept the keyboard: it was never deactivated and
every key sent to it arrived. Windows did announce a compose window, and with Outlook's window open the main window,
as the foreground during each of the product's drafts (2 of 2 first drafts, 4 of 4 with the window open), which the
person's program never noticed; under Windows' default lock that is where a product draft could take the keyboard.

The 20 s wait for a young Outlook (Q175 (a)) is in the "ready" time of every cold start for both: 20.8 to 21.1 s.

The last row matters for `display`: when Outlook runs only because OutlookAI started it, closing the last window
ends it. The route needs today's lifetime pin (a hidden Explorer) whenever it shows a draft, as the product does.

**Under Windows' default lock (run 8a).** Run 8 put Windows' default lock, 200 s, in effect for its whole session,
so a program may take the keyboard once nobody has typed for that long, and measured the same drafts again (the commit
of today's product: 5697af5d):

| Drafts saved, the person typing | The HTML route | Today's product |
|---|---|---|
| First draft after Outlook was started for it, window-less (3 starts) | 3 of 3: no window; 50 to 131 ms | 2 of 2: a compose window shown on screen; the keyboard kept; 1.9 and 2.0 s |
| Later drafts in that Outlook | 9 of 9 nothing; 64 ms median, 262 ms at most | 2 of 2 nothing; 0.47 s |
| Outlook with its main window open | 10 of 10 nothing; 60 ms median | 4 of 4 no window shown, the keyboard kept; 0.38 to 1.08 s |
| Outlook's main window minimised | 2 of 2 nothing; 35 ms | 2 of 2 no window shown; **1 of 2 took the keyboard for 824 ms**, and 6 of the 15 keys typed then went to Outlook; 0.34 and 0.37 s |
| After 215 s without any input, so the lock had run out (runs 8a and 8b) | 3 of 3 nothing; 51 to 69 ms | not measured |

**Drafts opened for the person** (`display`, on by default; runs 8a and 8b). Each displayed draft was looked at where
it stood, pictured, clicked on its title bar by the person in some steps, and closed by the person:

| Draft displayed | The HTML route | Today's product |
|---|---|---|
| In a window-less Outlook, the first one | on the screen, where Outlook opens a message window (130,130 or 25,25; maximised on the indexed guest), with the AI pane, the keyboard kept: 3 of 3 (picture `pictures/display-cold-route.png`) | **off the screen**, at -32000,-32000, with only a flashing taskbar button: 2 of 3 (picture `pictures/display-cold-today.png`), fixed on master since; no AI pane in 3 of 3 |
| The person closes it | with the lifetime pin made first Outlook lives on, 6 of 6 (four route drafts, two of the product's in the same Outlook); without it Outlook ended, 1 of 1 | Outlook **ended** with the close, 1 of 1, in a start where only the product drafted |
| Outlook with its main window open | on the screen with the pane; the keyboard kept in the first, taken in the second (588 ms, 1 key) | on the screen with the pane; the keyboard taken 2 of 2 (2.1 and 2.0 s; 33 and 31 keys went into the draft) |
| Outlook's main window minimised | on the screen with the pane, the keyboard kept, 1 of 1 | the same, 1 of 1 |
| The second one in a window-less Outlook | on the screen with the pane; the keyboard taken (621 ms, 2 keys) | not measured |

One instrument detail matters here: the person's program in runs 5 and 8 is a window of the test's own process, and
that process also makes every call to Outlook, for the product and for the route alike. Windows lets the program in the
foreground hand on its right to the foreground; in use, OutlookAI's server is a program of its own in the background,
which has no such right. So run 9 measured again:

**The person in a program of his own (R10, run 9).** The person's window belongs to another process than the one that
drafts, as in use; he clicks back into it before every draft and types on. Outlook has its window open. Under each of
the two locks, in this order: three drafts displayed by the route, three by the product, one saved by each. The two
locks gave the same result, draft for draft.

| | The HTML route | Today's product |
|---|---|---|
| Displayed, on the screen | 6 of 6 | 6 of 6 |
| Displayed, took the keyboard | **2 of 6**, for 0.6 s: under each lock the third, the one after he had clicked in a shown draft | **6 of 6**, for 2.0 to 3.1 s |
| Displayed, with the AI pane | 4 of 6: under each lock not the second, also after his click in it (picture `pictures/display-route-without-pane.png`) | 6 of 6 |
| Time until displayed | 0.13 to 0.35 s; the first of all 1.5 s | 1.6 to 1.8 s; the first of all 3.3 s |
| Saved, took the keyboard | 0 of 2 (49 and 50 ms) | **2 of 2**, for 1.1 and 1.0 s (0.77 and 0.63 s to make) |

The poll of the foreground and the person's own activation messages agree on every line; the count of keys that went to
Outlook is not usable in R10 (it counted every key) and is left out.

**When a displayed route draft takes the keyboard.** Over runs 8 to 10, 14 were displayed with the keyboard watched.
Four took it, 588 to 621 ms each, and for each the draft made just before had been displayed and the person had clicked
in it; for none of the other ten was that so, and none of them took it. Clicking back into his own program in between did not prevent it (2 of 2). After a draft that took the
keyboard, the person's close asked whether to save, because his keys had gone into it. Today's took it in 9 of 13, 2.0 to
3.1 s each. The route shows its draft with the same plain `Display()` the product uses, so what is left is Outlook's own
doing at that call; keeping the keyboard there is a question of its own, the same for both ways, and part A's subject.

**The missing pane.** With the add-in, 13 of 15 displayed route drafts had the pane. Outlook keeps the window of a closed
mail and opens the next mail in it (runbook section 4.17 on master); both windows without a pane were the draft after a
closed one, shown without coming to the front. The add-in adds its pane at a window's first `Activate`, so the likely
cause, not proven, is that this event does not reach it in a window Outlook uses again.

**Three more states (R11, run 10).** All under Windows' default lock:

| State | The HTML route |
|---|---|
| Without the add-in (not loaded for that start; Outlook itself said so) | the same: 2 saved drafts showed nothing, one displayed draft stood on the screen at 25,25 and left the keyboard alone; no AI pane, as there is no add-in |
| The person starts Outlook, as from the Start menu, while the route drafts in a window-less Outlook | his window came in 0.25 and 0.35 s, in front, and stayed in front; the drafts went on, one of them slowed to 0.45 s; no mail window showed |
| He closes that window again, with no pin | **Outlook ended** 0.2 s after, and the next draft failed |
| The same with today's pin made first | Outlook lived on with no window, and every draft went on: 37 of 37 |
| Two servers drafting at once, six drafts each | 12 of 12 made, in 0.39 s together, each the same as one made alone; nothing shown, the keyboard kept |

In the start without the add-in today's product was measured too: its displayed draft stood off the screen and held the
keyboard there for 2.4 s, so 40 of 61 keys went to a window nobody could see.

The minimised row's loss was today's product's own, and not after a click in Outlook (the person had typed 0.6 s
before). Part A of this question measures today's product and Outlook's own editor in depth.

### 2. The drafts compared (R1, R4, R5)

The composer beside the product, each case the product's draft beside the route's. The table is version 3 (run 9: 23
kinds of draft in R1, 13 the same and 10 the same but (*)); R4's rows are version 2 (run 8b), which differs from version
3 in the heading alone:

| Case | Text without markup | HTML text (a heading, bold, a list, a table) |
|---|---|---|
| New mail, no signature or the simple one | the same (2 of 2) | the same (2 of 2) |
| New mail, the signature with a logo and a link | the same but (*) | the same but (*) |
| Reply, reply to all, forward, no signature or the simple one | the same (4 of 4, in run 8a and again in run 9) | the same (3 of 3; version 2: the heading in another font) |
| Reply, reply to all, forward, the signature with a logo | the same but (*) (3 of 3, twice) | the same but (*) (3 of 3) |
| `update_draft`: the route on today's draft, on its own, today's on the route's | the same, the same but (*), the same | - |
| A second HTML body ending in a paragraph (new mail, reply) | - | the same, but for (*) with the logo (4 of 4) |
| Outlook's compose font changed (Aptos 10 pt, dark blue) | the same, new mail and reply | the same |
| The account writes plain text (Outlook's default format) | the same: a plain-text draft, text and signature character for character (2 of 2) | - |
| A reply to a plain-text mail | the route's keeps the quoted original; **today's loses it** (2 of 2; section "Found beside the task") | - |
| The account writes rich text | the route writes an HTML draft: Word's layout of it the same as of today's rich-text draft (2 of 2), the format HTML where today's is rich text | - |

(*) **The hidden code of a link.** Word keeps a link as a field. The field's code - characters Word never shows,
prints or sends - carries the font of the text around it in today's draft and the link's own font in the route's;
every character a person sees has the same font, size and colour in both.

**The heading, closed in version 3.** Today's draft writes an HTML heading in Times New Roman 24 pt bold - Word's rule
for an `h1` it takes in. Version 2's reply wrote it in Aptos 24 pt bold, because Outlook's reply carries no rule for `h1`
(pictures `pictures/reply-html-today.png` and `pictures/reply-html-route-run8.png`), and its new mail carried the rule
also without a heading. Version 3 adds Word's rule only when the body has a heading, as Word does: the heading is the
same in every reply, reply to all and forward (6 of 6, run 9; picture `pictures/reply-html-route.png`), and in the update
of such a reply.

Comparing Word's style definitions in every pair (not only the paragraphs in use) found nothing else: the only other
difference was the number in the name Word gives the person's compose style (`EmailStyle18` against `EmailStyle19`).

**Rich text.** For an account whose default is rich text the route writes HTML, and Outlook keeps the draft as HTML.
In the window the two look alike; today's rich-text draft carries the logo as an embedded picture, which Outlook counts
as an attachment (a paperclip in the list), the route's as an inline picture. Turning the route's HTML into rich text
afterwards made it worse (17 differences, fonts lost). Whether a rich-text account should get an HTML draft is a
question for the owner.

### 3. Signatures: Outlook's own menu and update_draft (R7, R5)

- **Outlook's own Signature menu works on the route's drafts as on today's** (run 8b, R7; 3 of 3, the same result
  each): the person picks a signature from the Message tab's Signature menu, and Outlook replaces the old signature
  with it, or, in a draft without one, puts it in - above the text, in today's draft as in the route's. Afterwards the
  drafts are the same but for one thing: the empty line under the new signature has 5 pt of space above and below it
  in today's draft and none in the route's, which moves nothing but the end of the mail; and, in the HTML reply,
  version 2's heading.
- **`update_draft` changing or removing the signature** gives the same draft from both, 4 of 4 (the hand-built
  signature and the one Word saved, each changed and removed).
- **A signature Word saved itself** (R5, run 9): the same but (*), 4 of 4 (new mail with plain and with HTML text, reply,
  forward). Word had saved the logo twice, as a PNG for its own markup and as a GIF for other programs; the route
  attaches the GIF, which the signature's `<img>` names, where today's draft carries a PNG Word made anew. In the window
  the logo has the same size and place. Run 8b's route draft showed a picture Word could not load: the test had not
  copied the pictures Word saves beside the `.htm`, a fault of the test, mended for run 9.

### 4. What a person does with a draft (R1, R4, R6, R8)

- **Typing in an opened draft**: the person's first words at the top of a new mail and of a reply get the same
  style, font, size, spacing and language in both (Normal, Aptos 12 pt, no space before or after, Dutch; 2 of 2), and
  under a changed compose font the same again (R4).
- **Opened and closed unchanged**: no question, 4 of 4 (new mail and reply, each way; R6).
- **Changed by the person, saved, then updated**: both ways replace the person's changed text with the new text and
  keep the signature, and the route's update of today's draft and of its own gives the draft today's update gives
  (2 of 2; R6).
- **An update while the person has the draft open** (R8): the route rewrites the draft in 40 to 58 ms, and the open
  window stays and shows the new text (picture `pictures/update-open-route.png`); today's `update_draft` (315 to
  374 ms) closes the person's window, 2 of 2. Words the person had typed and not saved are lost with both, 1 of 1 each.

### 5. As received (R1)

A new mail with plain text, one with HTML text and a reply, each with the logo signature, sent by both ways through
the guest's loopback mail sink to the test account itself (run 8a). Outlook shows each pair alike (pictures
`pictures/received-reply-today.png` and `pictures/received-reply-route.png`; the subjects differ only because the
test gave the route's reply its own subject, to find it). Word's layout of the received mails is the same but for (*).

The logo arrives differently. Today's draft carries it as Word saved it again, a 4,345-byte PNG, and the received
copy has Outlook's "hidden" property on it; the route attaches the signature's own 788-byte file, and the received
copy has no "hidden" property and attachment flags 5 where today's has 4. Outlook shows no paperclip on either.
Whether another mail program would list the route's logo as an attachment was not checked: the sink hands each mail
to Outlook and deletes it, so the mail as sent was not kept.

### 6. Our own Word (R2)

OutlookAI starting Word itself, through COM, as `WINWORD.EXE /Automation -Embedding` (runs 4, 8a
and 9):

- **The start shows nothing.** Word was ready in 271, 282 and 270 ms (313 and 359 ms with the person's own Word already
  running), its first document in 70 ms more; every window it made stood hidden, and a watch of every
  Word window on the desktop saw none of ours shown or brought forward until the person's own Word came in (below).
  It took 90 MB of memory (27 MB of its own). Quit took 2.4 s.
- **The person's own Word, already running, is left alone.** Ours is a separate process, and his window and
  document were untouched when ours quit.
- **But the person's own Word, started while ours runs, opens inside ours.** A double-click on a `.docx` and Word
  from the Start menu, 3 of 3 each (runs 4, 8a and 9), started no Word of their own: the document opened in OutlookAI's hidden Word,
  which became visible - a splash "Opening - Word" and then his document, maximised, with the foreground. His
  document is then one of the documents of OutlookAI's Word, and Word's `Quit` closes every document it holds (not
  tried with his: the test closed it itself). Microsoft's support pages describe this for a Word started through
  automation and give no setting that keeps such a Word to the program that started it.
- **A client that dies leaves its Word running.** With the client killed, its hidden Word was still running 420 s
  later in run 4, and 60 s later in runs 8a and 9, 3 of 3; the next start made a new process beside it, and the test ended
  the orphan.
- **The draft** (run 9, 2 of 2). Our Word wrote a new mail with the logo signature through the product's own compose
  code, on Outlook's mail template `NormalEmail.dotm`, and saved it as HTML, which was then put into an Outlook draft the
  way the route does. It took 1.6 and 1.5 s and 40 to 47 ms to save, and 121 to 128 MB of memory. The text and the
  signature look as today's; the differences: the logo is a GIF; its line's own font is Aptos 12 pt where today's is Arial
  10 pt, hardly visible unless he types there; and the hidden bookmark that marks the signature covers one line where
  today's covers four, so that a later change of the signature would likely replace that line alone (inferred, not
  tried). Replies and forwards were not made this way: Word cannot make the quoted original, which Outlook's `Reply()`
  gives, so the route's placing of the text would be needed all the same.
- A product draft opened in our Word kept its signature bookmark (86 characters over 4 paragraphs).

## The code

What the route would take out, keep and add, counted on master at 5697af5d (at fa149072 `ComposeSurface.cs` has 856
lines: the parking has gone already, the promotion has not):

- **Goes:** the promotion, the half of `McpServer/OutlookAI.Core/Com/ComposeSurface.cs` that shows, parks, hides and
  reads a compose window's editor - about 450 of its 903 lines (`PromoteForWordEditor`, `ObtainWordEditor`,
  `ReadEditorDirectly`, the window snapshots, `Park` and the editor gate); the held-document compose in
  `OutlookComSession.cs`, `ReviseHeldDocument` and `ComposeReopened`, about 300 lines; the promotion's two fields in
  the session registry (`PromotedUtcTicks`, `DirectRefused`); and with them the path the crash of runbook 4.15 sits in.
- **Stays:** the lifetime pin and the show-me window, about 330 lines of `ComposeSurface.cs` (`TryPinProcess`,
  `AddShowMeExplorer`, the pin's record and its close): the route needs the pin at every draft in an Outlook that runs
  only because OutlookAI started it, saved ones too, as today's compose makes it (section 1). On master,
  `OpenedWindows`, which puts a draft opened for the person on a monitor. The session registry with its pin record. The
  20 s wait for a young Outlook, which guards against a deadlock with the Teams add-in (Q175 (a)), not the editor.
  `SignatureText`. And `McpServer/OutlookAI.Core/AddIn/ComposeDocument.cs` (928 lines), with which the add-in's pane
  edits a draft open in its own window.
- **New:** the composer. A head built from the machine's own settings (the compose font in Outlook's options, the
  Normal style and the editing language); the text as Word writes it; an HTML body passed through with Word's rules
  for headings, lists and tables; the signature block with its pictures attached inline and the `_MailAutoSig`
  bookmark as Word writes it; a reply's or forward's text placed above the header block; the plain-text body for an
  account that writes plain text; and the update of a draft's own region. The prototype is about 450 lines
  (`T2/Q223Route.cs`, `Q223Compose`); product code with its tests would be more. It takes the place of today's
  fallback, the pre-Word splice `ComposeByHtmlSplice`, which places the text at the top of the HTML and knows no
  signature.
- **Upkeep:** the composer copies what Word writes, so it has to follow Word. A new Office that changes its theme,
  its head or the way it writes a bookmark shows as a difference in a live comparison like R1, which would have to
  stay in the suite and run on each new Office.

## Office LTSC 2021

No test machine has Office 2021, so nothing here is measured on it.

- **Likely the same:** every object-model call the route makes (`Items.Add`, `Reply()` and `Forward()` without an
  inspector, `HTMLBody`, an attachment with a content id, `Save()`, `Display()`), the hidden Explorer that pins
  Outlook (the pin was first measured on Office 2021, D49), the `_MailAutoSig` bookmark and Outlook's own Signature
  menu, and Word's rules for reading HTML (a bare paragraph becomes "Normal (Web)", a heading Times New Roman 24 pt):
  all older than 2021.
- **Different, and read on the machine:** the fonts. Office 2021's default is Calibri 11 pt where 2024's is Aptos 12
  pt; the composer reads the compose font and the Normal style from the machine, so it follows.
- **Unknown:** what version 2 of the head writes as fixed values taken from Office 2024 - the link colours (#467886
  and #96607D, Office 2024's theme; the theme of Office 2013 to 2021 has #0563C1 and #954F72), and the generic font
  family it gives the theme font. On 2021 a link in a route draft could have another blue than in the product's.
  Reading the colours from the machine's theme would settle it; a comparison like R1 on a 2021 machine would show it.
- **Our own Word:** a Word started through COM taking in the documents a person opens is documented by Microsoft since
  Word 2000 and was reported again in 2021 and 2023 by a signature tool that runs Word hidden (Set-OutlookSignatures),
  so likely the same on 2021.

## Found beside the task

- **Today's product drops the quoted original of a reply to a plain-text mail.** The draft holds the new text and
  the signature and nothing after: no "Original Message" block (4 of 4: runs 5 and 8b, each with and without a
  signature, Office 2024; pictures `pictures/plainreply-today.png` and `pictures/plainreply-route.png`). The route's
  reply keeps it.
  The likely cause, not proven: `ReviseHeldDocument` replaces to the end of the document when it finds no boundary
  (`replaceToEndWhenNoBoundary`), and a plain-text reply has no `_MailOriginal` bookmark to find.
- **The product's signature change crashed Outlook once** (run 4, in R1's `update_draft` with another signature after
  the product had made and updated drafts in the same Outlook): the crash class of runbook 4.15,
  `mso40uiwin32client.dll` at +0x11D8C7. Later runs left that step out of R1; R5 and R7 changed signatures without it.
- **Word re-encodes the signature's picture.** The product's draft carries the logo as Word saved it again, 4,345
  bytes where the signature's own file has 788; the route attaches the file itself. As received, the product's
  picture has the hidden property and attachment flags 4, the route's no hidden property and flags 5. Outlook shows
  both mails alike, with no paperclip; other mail programs were not looked at.
- **The add-in's pane in a displayed draft.** `ThisAddIn` adds its pane when Outlook raises a compose window's first
  `Activate`. Displayed route drafts had it in 13 of 15 (runs 8 and 9; section 1). Today's first displayed draft in a
  window-less Outlook had none, 3 of 3; in Outlook with its window, 11 of 11 had it.
- **Today's displayed first draft let Outlook end when the person closed it**, 1 of 1 in a start where only the product
  drafted (run 8a), although the product makes a lifetime pin of its own there; master's runbook (4.17) saw Outlook end
  5 of 5 times when `update_draft` closed the only open draft. With the pin made by the same function before the route's
  first draft it lived on, 9 of 9. Why the product's does not hold was not looked into.
- **Outlook crashed in run 9** (OUTLOOK.EXE, `mso40uiwin32client.dll` at +0x11DA7E, the crash of runbook 4.15). It died
  while the test asked it for a plain `Reply()`, a call the route makes too. The route opens no mail window, and master's
  runbook found that this crash needs a signed draft of the product's, closed and released, together with a test that
  reads each draft in between; R1 does exactly that, in the same Outlook, for its comparisons. So the crash is most likely
  the comparison's, not the route's; that is inferred. Runs 5, 8 and 10 made 66 and more route drafts with no crash,
  too few to rule out a rare one.
- **Word splits words in the HTML it writes** with spans of its own (proofing marks such as `class=GramE`), so a
  search of a Word-written draft's HTML for a word can miss a word the draft shows. Run 5's "signature missing"
  lines were that, not a lost signature; the tests now read the text a person reads.
- **Outlook hides a compose window that is closed and keeps its window handle**, so a closed window still "exists"
  to Windows; only its visibility says it was closed.

## Master since

The product measured here is master at 5697af5d, of 2026-12-21. Read on 2026-12-26, by the difference to fa149072:

- **Where an opened draft stands is fixed there.** Its draft-window change (44e439d9) moves no window off the screen any
  more and puts every window OutlookAI opens for a person on a monitor. So the "off the screen" lines above are of the
  product before that change; runbook section 4.17 has its measurements.
- **The flash is not.** The first draft in an Outlook with no window still activates a mail window once, and hides it
  where it showed.
- **What a draft holds is unchanged:** nothing in the difference touches how the text, the signature or the quote is
  written, so the comparisons of sections 2 to 5 stand. Whether the change alters who gets the keyboard was not
  measured; it changes nothing in how the draft is shown but the place.
- **For the route** it adds one step: its `Display()` would go through the same `OpenedWindows`.

## Not measured

- **Office LTSC 2021**: no test machine has it (section "Office LTSC 2021").
- **The person opening the draft in the same second as the write.** R8 has the draft open before an update, R11 has
  Outlook opened during the drafts; a double-click on the draft at that moment was not tried.
- **A long hunt for crashes of the route alone**, as the product had (runbook 4.15 on master): not run.
- **Exchange and cached mode.** The guests' test account is a local store; the route's drafts in an Exchange
  mailbox, and their sync, were not looked at.
- **The product at fa149072** was not run beside the route (section "Master since").
- **Other content:** stationery and themes, a compose font in another face (Verdana did not take on the guest),
  right-to-left and East Asian text, signatures with tables or several pictures, Outlook's "Hide When Minimized",
  and how other mail programs show the received mails.
- **Why the pane is missing** in some displayed drafts, and what keeps the keyboard at a second displayed draft.

## Runs

All on branch `stream/w-223-b`; the results of each are in the gitignored `.work/guest-live-runs/<run>/` of the
worktree it ran from, the `q223-*` files under `results/<guest>/`.

| Run | Commit | Guest | Stages | Verdict |
|---|---|---|---|---|
| 1, `20261221-092310-unindexed-14662c6a41f8` | 14662c6a | Unindexed | R1, R2 | failed in a minute: a property Outlook refuses stopped the capture (fixed in 7ddb5da0) |
| 2 and 3 | b75353bf, 5119a9f3 | - | R3 to R8 | stopped while waiting for a guest, with the same fault |
| 4, `20261221-120016-unindexed-7ddb5da09066` | 7ddb5da0 | Unindexed | R1, R2 | tests 2 of 2 passed; OUTLOOK.EXE crashed once in the product's signature swap (runbook 4.15's class), so the sweep of test items is not proven for that run; the guest went back to its checkpoint |
| 5, `20261221-120305-unindexed-7ddb5da09066` | 7ddb5da0 | Unindexed3 | R3 to R6 | PASS, nothing left behind |
| 6, `20261221-120019-indexed-7ddb5da09066` | 7ddb5da0 | Indexed | R7, R8 | PASS, nothing left behind |
| 7a and 7b | 3c8a1d6b | - | all | stopped while waiting, for run 8's additions |
| 8a, `20261221-142746-unindexed-da51fe7b55eb` | da51fe7b | Unindexed | R1, R2, R3 | PASS, 3 of 3; nothing left behind; no crash |
| 8b, `20261221-143636-indexed-3252308ce47c` | 3252308c | Indexed | R4 to R9 | PASS, 6 of 6; nothing left behind; no crash |
| 9a, 9b and 9c | 7902880d, b5255151 | - | R1, R2, R10, R5 | stopped while waiting, for one run instead |
| 9, `20261221-152829-unindexed-b525515114e8` | b5255151 | Unindexed3 | R1, R2, R5, R10 | tests 4 of 4 passed; OUTLOOK.EXE crashed once during R1 (section "Found beside the task"), so the run reads FAIL and the sweep of test items is not proven for it; the guest went back to its checkpoint |
| 10, `20261221-154308-unindexed-2bbe4f6f3a87` | 2bbe4f6f | Unindexed3 | R11 | PASS, 1 of 1; nothing left behind; no crash |
