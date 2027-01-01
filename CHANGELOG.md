# Changelog

Everything notable that has happened to OutlookAI, newest first. The format is
[Keep a Changelog](https://keepachangelog.com/en/1.1.0/).

**A version here is a release tag, and nothing else.** `Tools/Publish-Release.ps1` derives it when a
release is cut: the latest release's major, minor and patch plus the bump asked for, then the
commit count. It stamps that version and the date on the section below `## Unreleased`, as
`## v<version> - <date>`. No version is typed into a project file, into this file or anywhere else.

**Entries are written as the work lands, never reconstructed at release time.** The release script
refuses a release while `## Unreleased` holds no entries.

**Every entry opens with one icon from a fixed palette, then a bold one-sentence headline, then the
whole of what happened.** The icon says what the entry *is*, not which group it sits under, so a fix
to a test carries the test icon and a fix that removes something carries the removal icon. The
groups are Keep a Changelog's: Added, Changed, Deprecated, Removed, Fixed and Security, in that
order, each at most once in a release. `Tools/Publish-Release.ps1` turns each headline into one line
of the GitHub release, with a *read more* link to that entry's lines in this file, and refuses an
entry that is not in this shape. The releases up to v3.1.0.325 were written one line per change,
before this format, and stay as they were published.

| Icon | Meaning | Icon | Meaning |
|---|---|---|---|
| ✨ | new capability | 🐛 | fix |
| 🔧 | behaviour or configuration change | 🔒 | security or permissions |
| 🗑️ | removal or deprecation | 💥 | breaking, or the reader must act |
| 📝 | documentation | ✅ | tests and the gate |
| 📦 | packaging, installer, release pipeline | ⚡ | performance |
| ♻️ | refactor with no behaviour change | ⬆️ | dependency move |

## Unreleased

OutlookAI is an add-in for classic Outlook on Windows. It puts an AI writing pane beside every mail
you write, and it installs a local mail server that lets AI apps such as Claude Code and Codex
search and read your mail and prepare drafts for you to send.

In the pane you can now go on typing while Claude works: it takes your changes into its answer. The
pane shows how long Claude has been at work, has a Stop button and no longer gives up after 2
minutes. It uses the newest Claude Opus, or another model you choose, and picks the signature that
suits the mail. You can edit every prompt and quick button in OutlookAI Settings.

When Claude rewrites a draft, your pictures, tables and formatting stay in it, and one Ctrl+Z takes
the rewrite back. Claude now sees the pictures and attachments of the draft you edit, which you can
switch off, and it gives a new mail a title.

OutlookAI now registers its mail server by itself in the AI apps it finds on your PC: Claude Code,
Codex and DeepSeek Harness. Those apps may use every one of its tools without asking you, sending
mail included; OutlookAI tells the AI to show you a mail and ask you before it sends it. You can
switch off both, the registration and the free use, on the AI apps tab of OutlookAI Settings.

The mail server answers within 45 seconds, and slow work goes on behind that answer. It no longer
hangs when Outlook stops answering. When it cannot finish something, it says what it did and whether
your mail changed. It works on POP3, IMAP and local data-file (.pst) mailboxes without creating
folders in them.

A search now finds what Outlook's own search box finds: the beginning of a word is enough, and names
and attachments count too. It answers when it can show that it misses none of the mail on your PC,
and names anything it left out. Otherwise it gives no results and says which mailbox is not
complete, why, and what helps. Some mail can be on the server and not on your PC: in an IMAP or
Outlook.com mailbox, in one Outlook is not connected to, and in an Exchange mailbox that is still
downloading. The first search there says so, and the same search sent again answers from the mail
on your PC. The slow full scan of a mailbox (`exhaustive`) is gone.

The AI apps can now work with your contacts as well: read, create, change, move and delete them. Every
contact is copied before it is touched, and a change can be undone for 90 days.

If you use 3.1.0.325, this release also repairs its dates. On a PC that writes the day before the
month, as most of Europe does, that version gets the date wrong on nearly all of the first 12 days
of a month when it looks for mail Windows Search has not indexed yet. From 2 to 12 January, for
example, it finds none of that mail and does not say so. That version could also take the wrong mail.
When the mail of a search result had been moved or deleted, and another with the same subject had
come in exactly some hours earlier or later, as an hourly report does, it read or moved that one.

The update installs itself after you close Outlook, takes about half a minute and keeps your
settings. When an AI chat is open at that moment, Claude Code in VS Code goes on by itself. With
Claude Code in a terminal, type `/mcp reconnect outlookai`; in Codex, start a new chat.

Releases are now built and signed on the maintainer's own computer, so they no longer carry GitHub's
build-provenance attestation. Many of the entries are about the test machines the project now runs
its mailbox tests on, and change nothing you install.

This release also changes OutlookAI's licence. It is now source-available under a Functional Source
License that becomes the MIT License five years after each release. Releases up to v3.1.0.325 were
published under the MIT License and stay under it.

### Added

- ✨ **Every draft is read back after it is saved, and one that is not what was asked is an error.**
  The five draft tools now open the draft again from the mailbox after their last save and compare
  it with what was asked: the letters and digits of the text above the signature and the quoted
  mail, whether the signature and the quoted mail are there, the subject, how many recipients of
  each kind it has and whether its attachments are there (question 223, answer a). After
  `update_draft` that goes for what the change had to leave as well: the text, the signature, the
  quoted mail and the files the draft had, also in a draft you have open on screen. Before, a draft whose text
  Outlook had not kept, or one with a file missing, was reported as made. A draft that differs is
  read three times more over about two seconds and is then an error that names the parts, never what
  is in them. The tools that make a draft say that it exists and give its entryId, so that the
  assistant can put it right or remove it; `update_draft` refuses with the reason
  `draft_not_as_asked`; the draft is not opened for you; and the audit log gets a line of its own.
  Compared with some 900 drafts stored in the measurements of question 223, the comparison found no
  difference in any. It does not see how a mail leaves Outlook, only what is saved. A look of its
  own comes before that, right after the text is written: the saved draft is opened again and its
  text compared with what it held before. When the edit is not in it, `new_draft`, `reply_draft`,
  `replyall_draft` and `forward_draft` put the text in as HTML and say so, and `update_draft`
  answers `edit_not_kept` with the draft as it was; the next draft then takes the other way into the
  editor. When the saved draft cannot be read, that is the answer, and the text is not put in a
  second time. An edit that changes no text, such as a picture alone, cannot be told this way. On
  test machines with Office LTSC 2024 and 2021 the look saw all four edits that a test made in a way
  Outlook does not keep, and passed the 202 drafts of the product's own, whose text was then in the
  mail that left.

- ✨ **The assistant can repair the search after your yes, with the new tool `fix_search`.**
  A search that would miss mail gives no answer and names what helps, and what helps is often one of
  these four repairs. Mails and other items that Windows Search cannot read, also when it is asked
  to once more, go to a folder "Not searchable" of the same mailbox. What Windows Search does not
  read there makes no search refuse, and an answer says how many mails that are. `move_mail` puts
  each mail back; a bounce, a receipt or a meeting request you drag back yourself. Nothing is ever
  moved out of the Outbox or Drafts, because a mail that waits there to be sent would never be sent.
  The Windows Search service is started when it is off, as a rule without a question from Windows,
  and stopped and started again when it is stuck, for which Windows may ask you for administrator
  rights. When it does not stop, its program is ended. An account that keeps only the last months of
  mail on the PC is set to keep all of it. Searches of it then refuse until you have restarted
  Outlook, and after that say how many of its mails are still on the server only; the same goes when
  you change that setting yourself. And a mailbox that nothing helps can be left out of searches.
  The first call of a repair changes nothing: it is held back, and the assistant gets what would
  happen, to how many mails and where they go, to tell you and to ask. The same call sent again
  carries it out, without a code. If what it would change is no longer the same by then, it is held
  back anew. When you told the assistant in your own words to repair without asking, it does so at
  once. Such words cover only mails you were told of one by one: a refusal names 10 at most, and a
  move of more is held back once all the same, with the number, because so many can also mean that
  the index lost a part of the folder. A repair is not offered where it cannot help, such as for a
  Windows Search that somebody disabled or a period that a policy sets. Every repair is in the audit
  log. None of them promises a cure: the next search shows it. On a test machine Outlook had
  downloaded the older mail of an account that was set to keep all of it 155 seconds after the
  restart, and two more times not by itself, in 45 and in 15 minutes. When its folder was then shown
  in Outlook, all of it came in 11 seconds, and the assistant is told so (question 260).

- ✨ **A mailbox that cannot be searched can be left out, and comes back by itself.**
  A search refuses when it cannot find every mail, so one mailbox that Windows Search cannot index
  would stop every search over all mailboxes. The assistant can ask whether to go on without that
  mailbox, and after a yes every answer names it as not searched. This is offered only where neither
  time, a connection nor a repair helps, or where you do not want the repair. As soon as all its
  mail can be searched it takes part again in that same search, and the answer says so once; while
  Outlook may still be fetching its older mail it stays out. OutlookAI Settings lists the mailboxes
  left out on the Outlook tab with the reason and the date, and "Search again" takes one back at
  once. `list_accounts` and `outlook_health` name them too (question 270).

- ✨ **The AI apps can read, create, change, move and delete your contacts, and undo it for 90 days.**
  The mail server has four new tools. `list_contacts` lists the contacts of every contacts folder of
  every mailbox in short, filtered by words or by a phone number however it was written, and names what
  could not be read. `read_contacts` gives every filled field of a contact, its own fields and its
  attachments included. `change_contacts` creates, changes, moves and deletes, contact groups too, in the
  order given, and stops at the first entry that is not done. Everything is checked before anything is
  written. A contact that changed since it was read is not written over, one in somebody else's mailbox
  is written only when the call names that mailbox, and a value Outlook stored in another form than asked
  is told. A deleted contact goes to Deleted Items. A contact that goes to another mailbox takes its
  birthday and its anniversary along from the one calendar to the other, where Outlook itself leaves them
  behind and can double them when the contact comes back. When Outlook refuses a move or a delete, the answer
  says that the contact is still where it was, or that a copy of it can be in both mailboxes, and nothing
  is deleted to settle that. Before a contact is touched it is copied whole to
  `%LOCALAPPDATA%\OutlookAI\contacts`, where the copies stay for 90 days, or until OutlookAI is
  uninstalled. `undo_contact_changes` puts one call back from them, also after Deleted Items was emptied,
  leaves a contact that was changed since as it is, and can itself be undone. The birthday of a contact
  that the call made leaves the calendar with it. Notes are read and set as
  plain text: `read_contacts` says when they have formatting, and an undo brings the formatting back.
  Finding doubles and merging them is for the assistant: the tools give it every value, and
  `change_contacts` tells it to ask you before it changes what it picked by itself. `create_folder` makes
  a contacts folder under a contacts folder, and `save_attachment` saves the picture of a contact.

- ✨ **`outlook_health` says for each mailbox whether searches can find every mail.**
  A search reads the Windows index, so a mail Windows Search never indexed is not found, and nothing
  said so. Health now compares how many mails Outlook and the index hold in each folder and answers
  under `searchCheck`: `complete`; `behind`, while Windows is still working or may not have heard of
  the change yet; `stopped`, when its service does not run, was paused or has stood still for longer
  than 8 minutes, and then equal numbers count for nothing; `noAnswer`, when it did not say in time
  what it is doing; `unreadableMails`, when Windows is done and mails are missing, with the folders
  they are missing from; `moreInIndex`, when the index still lists mail that is gone from a folder
  that holds other mail, which can go on for weeks and is no sign that any is missing; or
  `cannotJudge`, with the reason: a mailbox kept on this PC only in part, one read from its server,
  an Exchange mailbox of which no mail is here yet, one that Windows Search leaves out or has not
  taken in yet, a data file that was moved after it was indexed, or a count that failed or was not
  done in the 8 seconds health has for it. Of a mailbox Outlook is not connected for, an IMAP or
  Outlook.com mailbox, and an Exchange mailbox whose server holds mail that is not on this PC yet,
  it compares the mail that is here, and says beside the verdict that the server can hold more. Only
  folders for mail are compared, and a data file without a single mail, one that holds only contacts
  say, is complete whether or not the index knows it. Windows Search calls itself idle until Outlook
  has told it of a change, so missing mail is final only once the numbers have stood still for 40
  seconds; until then the verdict is `behind`. A search waits those 40 seconds itself, and has a
  mail that is still missing read once more before it calls it unreadable; the check only looks. It
  opens no mail: the index counts every folder in one query and Outlook reads each folder's own
  count. A search makes the same comparison for the folders it covers, with the mail it read from
  Outlook itself counted in, before it answers. `status` does not change with it. An Online Archive
  or another mailbox that is read from its server is asked for its first mail once, not at every
  check. The check compares how many mails there are and reads none of their words, so it does not
  prove that Windows read the text of every mail and attachment; the answer says so. Outlook does
  not say whether an Exchange mailbox has finished downloading, so OutlookAI asks its server how
  many mails each folder holds and names the number that is not here, with the folder most of them
  are in. It asks in a session of its own, which shows no window and changes nothing, and which took
  0.8 seconds for one mailbox (measured 2026-12-28). A mailbox that is whole is not asked again for
  a day. Where the server gives no answer, the answer names the mailbox as one of which this was not
  checked, and OutlookAI asks again after five minutes. Which mails are missing from a folder is
  found by pairing Outlook's list of it with the index's; a refused search and `fix_search` name
  them.

- ✨ **Every tool answers within 45 seconds, and slow work goes on behind the answer.**
  Decided by the maintainer: "make everything either fast or async for slow calls so they become
  fast as well" (2026-12-26), and on 2026-12-28 this way of doing it (question 265 (a)). The AI apps
  give up on a tool that takes long, each at its own limit: DeepSeek Harness after 60 seconds, Codex
  after 300. The answer was then lost, and the work went on unseen. Now a call that is not done
  after 45 seconds answers `still_running` with a value in `call`, and the new tool
  `wait_for_result` gives that call's own result as soon as it is there, or says after another 45
  seconds that it still runs. The `still_running` answer tells the AI that this is usually within 45
  seconds, because on a very busy PC it can take longer. The same call made again after that answer
  joins the first one: while it runs, and also when it has ended, its result was not fetched and no
  other call came in after the first one did, not even before its `still_running`: that call may
  have changed what the first read. The answer then says that nothing ran twice, and that sending
  the call once more runs it anew. It also says at what time that result was made, and of a search
  or another tool that only reads that mail which came in after that is not in it. Two equal calls
  sent side by side both run, because both can be meant. A draft, a move or a send that finished
  after the app had given up, or after an Esc, gives the repeated call its result and is not done a
  second time. A call nobody waits for any more stops at its next step: what Outlook is already
  working on runs to its end, and other calls wait for it. A slow call's result can be fetched once,
  stays in memory for at most an hour and is never written to disk, by the maintainer's answer to
  question 269: "the result stay in mem for max 1 hour. And can only be fetched once. Once fetched
  the mem is released." The value is 128 random bits, so that no other chat can guess it, and
  appears nowhere but in the answer to the caller. Two agents that ask the same at once each get a
  value of their own, and each fetches the result by it. Opening an item, going to a folder and
  showing search results are done again when they are asked again: they change nothing, and you may
  have closed the window since. Of 19,188 answered calls in the logs of one PC on v3.1.0.325, one
  took longer than 45 seconds. BrowserAI is to do the same with the same words and numbers: the
  contract between the two, in eleven points and decided by the maintainer on 2026-12-28 (question
  267), stands in `McpServer/README.md`. The tests in `T1/RunningCallsTests` hold the rules on a
  clock of their own, and `T3/SlowCallCiTests` runs the server with a stand-in for Outlook that is
  slow or hangs.

- ✨ **Claude writes the title of a new mail, and keeps that of a reply or a forward as it is.**
  The wish "Add email title to the AI for new emails" (GitHub issue 1), built as the maintainer
  decided in question 285, 2026-12-28. Until now Claude never saw a mail's title, so a new mail it
  drafted went without one. "Draft new email", "Edit current draft" and the quick buttons now tell
  it the title the mail had when its window opened, which on a reply or a forward is the one Outlook
  made. Claude leaves that one alone unless it is empty or you ask for another, and gives a new mail
  a short one in the language of the mail. An edit is also told the title that is there now. A new
  draft is not told the one Claude wrote for the old draft, no more than the old draft itself; when
  its answer names no new title, the mail gets the one it opened with again. A title you typed
  yourself is yours: both buttons tell Claude so, and it stays unless you ask for another. Changing it
  while Claude works counts like a change in the text. The pane's status line says when the title was
  written or changed, with the one that was there before. "Edit selection only" does not touch the
  title. A reply or a forward with another title stays in its conversation.

- ✨ **Claude sees the pictures and attachments of the draft you edit.**
  The sidebar gave Claude the text of a mail and nothing else, so "describe the chart below" or
  "does my price match the attached offer?" could not work. The maintainer's answers to questions
  262 and 263, 2026-12-28: an edit gives Claude a full copy of what is in the draft, "Draft new
  email" nothing. So "Edit current draft", "Edit selection only" and the quick buttons send every
  picture, chart, drawing and Office object in the draft and in the quoted mail, as it looks in the
  mail, under the name the draft's text has for it, and every attachment, those of a forwarded mail
  too: pictures, PDFs as they are, and the text of Word, Excel, PowerPoint and text files. Of
  anything else, an attached mail and a file with a password among them, Claude gets the name and
  the size. The pictures of your own signature and 1x1 tracking pictures stay out. A picture on the
  web that Outlook did not download goes by name, and none is fetched for Claude: in a reply or a
  forward Outlook itself puts a white picture in its place, with "Image removed by sender", and
  reading such a draft asked nothing of the web (counted on a test guest, 2026-12-29). Where Outlook is
  set to show web pictures and cannot get one, because it is gone or the PC is offline, Word draws a
  frame with a red cross and "The linked image cannot be displayed" in its place. Claude gets that by
  name too, as it does a picture that the quoted mail has lost (Office LTSC 2021 and 2024, 2026-12-30).
  Each picture is drawn anew on your PC first, in memory and at most 1,568 pixels wide or high, so
  what you cropped away, where a photo was taken and with which camera never leave it. The pane says
  what goes along - "3 pictures and offerte.pdf go to Claude" - and names what went by name only,
  with the reason. OutlookAI sets no limit of its own, but Claude Code leaves out what goes over 24
  MiB of base64, about 18 MB of pictures and PDFs, without a word (measured on 2.1.358), so the
  largest stay out and are named. An attachment you add or take out while Claude works counts as a
  change, like typed words. "Give Claude the pictures and attachments of your draft" on the Claude
  Code tab of OutlookAI Settings turns it off; README says what leaves your PC and to whom.

- ✨ **You can go on typing in a draft while Claude works on it.**
  The maintainer's answer to question 264, 2026-12-28: "once the ai returns, can we give it the new
  version (if there are any changes) and ask the ai to account for these [...] Then repeat until the
  answer the ai gives is based on a version not touched since the last call?" An answer used to take
  the place of the whole draft, and what you had typed while Claude worked was lost. The pane now
  looks at the draft first. When nobody touched it the answer goes in. When somebody did, the answer
  stays out and Claude is asked again, with the draft as it stands, its own previous answer and what
  changed, and is told that what you typed or took out stays that way unless your instruction
  clearly asks otherwise. The pane then says "Incorporating changes since the last AI call..." and
  the running time. There is no limit on the number of calls: Stop, closing the draft or a failed
  call ends it, with the draft as you have it. Looking at the draft and putting the answer in are
  one step on Outlook's own thread, so nothing can be typed between the two. A change is anything you
  do to the text of the draft or of the quoted mail, to a picture, table, attachment or other object
  in the draft, or to its bold, italics, links and lists. A signature that OutlookAI or Outlook sets, a mail
  that saves itself, a spelling mark, a color and blank lines around the text are none. With "Edit
  selection only" the answer takes the place of the selected text as it stands by then; when nothing
  of it is left, the request ends and says so. After "Draft new email" Claude is still not given the
  draft that stood there before. What you typed after the press goes along, marked as typed since; of
  a line you changed, that is everything from the first change to the last.

- ✨ **The AI pane shows how long Claude has been working, and has a Stop button.**
  Until now it said "Processing..." until the answer came, and nothing could end a request but its
  time limit. The status line now counts - "Working... 3 min 20 s" - and says what Claude Code last
  reported: waiting, thinking, writing, or trying again after an error. Stop has Claude Code break off
  its answer, and the draft stays as you have it. A Claude Code that has not done so after 10 seconds
  is ended, with every program it started. A request also ends when its draft closes, and in the
  reading pane when its reply closes or the next one opens, so a late answer no longer reaches the
  wrong mail. The pane then says so: in the window the reply was popped out into,
  else when a reply is in the reading pane again. Windows ends a request too when Outlook closes or
  crashes. None of that ended one before. Stop takes no press in the first half second, or the time
  set in Windows for a double-click: a double-click on the button that begins a request could land
  its second click there, and end what the first had begun.

- ✨ **"Draft new email" asks before it replaces a draft that holds something.**
  It starts over from your instruction and sends Claude neither the draft nor the earlier turns,
  which is its job, but one press by accident lost the draft. When there is text, a picture or a
  table above the signature, the first press now only changes the button to "Replace the draft?
  Press again" for 5 seconds. A double-click counts as one press. An empty draft starts at once, as
  before. The new draft then takes the place of everything above the signature and the quoted mail,
  pictures and tables included, and takes no bold, list or centring over from it. The pane names the
  pictures and tables that went, and one Ctrl+Z brings the old draft back. A picture or a table you
  put in after the press stays.

- ✨ **The AI reads and writes bold, italics, links and lists in your draft, and leaves the rest alone.**
  The pane sent the AI your draft as bare text and wrote its answer over all of it, so every edit
  cost you the formatting, and asterisks in an answer stood in your mail as asterisks. Now the AI
  reads the draft's bold and italic words, its links and its lists in Markdown, and what its answer
  says of them becomes Outlook's own formatting. Only what differs is written: a line the AI repeats
  is not touched, and in a line it changed only the changed words are. So everything the AI is not
  shown stays too: fonts, colors, underlining, spacing, links to a file, and the empty lines above
  and below your text. A line that goes or comes leaves the lines beside it their alignment and
  spacing, and an item the AI adds joins the list it was added to. A link that runs over two lines,
  such as a button or an address you pasted, stays as it is: the AI sees a marker for it with its
  words, as for a picture. "Edit selection only" works the
  same way. What you typed yourself stays what it is: an asterisk in a calculation, a dash before a
  name, a date at the start of a line, a file's path. A link to an address that is neither in your
  draft nor in your request shows that address in the text, because a received mail can try to talk
  the AI into one. Headings, tables and code in an answer are still text. When the AI answers with
  the draft as it was, the sidebar says so. Its note about a changed prompt, and README, say what
  the AI can set.

- 🔒 **AI apps run OutlookAI's tools without a prompt, `send` too; the AI is told to ask before it sends.**
  The maintainer's answers of 2026-12-21 to BrowserAI's questions 231 and 232, in his words: "again,
  for every tool from every mcp on every harness for every llm registerd by RegisterAI." OutlookAI's
  own instructions still tell the AI to show a mail and ask before it sends it. One box on the AI
  apps tab of OutlookAI Settings, "Let the AI apps run OutlookAI's tools without asking each time",
  holds the choice for every app and is ticked by default; cleared, it has OutlookAI take that
  approval away again, at once and at every update and Outlook start, and each app then decides
  whether it asks. In Codex the approval is a line in OutlookAI's entry; in Claude Code it is the
  rule `mcp__outlookai__*` in the person's own Claude Code settings, which RegisterAI writes itself
  because Claude Code has no command for it; DeepSeek Harness always runs a server's tools without
  asking, and its line on the tab says so when the box is cleared. While nobody has used the box, a
  line a person wrote, `prompt` in Codex say, stays, and so do a rule for one tool, such as asking
  before `send`, and a `disabled_tools` list. `outlook_health` reports the switch and each app's
  word.

- ✨ **OutlookAI registers itself in Claude Code, Codex and DeepSeek Harness, with a switch for each.**
  Decided by the maintainer on 2026-12-15 (Q246), in his words: "do it the same as browserai"; the
  same evening (Q250, Q252): "I want registration (if enabled in the browserai settings and by
  default it is) to make sure the registration is re-done if need be on every install, update and
  launch so that it follows the settings as set in browserai. Communicate to outlookai that I want
  it to function there the same way."; and on 2026-12-26: "I'd rather have outlookai and browserai
  not specify any speccific harness and just call registerai. Registerai then registers everything
  it supports and reports it if there is any issue." So setup at every install and update, the
  add-in at every Outlook start, off Outlook's own thread, and Settings when a switch changes make
  one call to RegisterAI, the maintainer's own registrar, which ships with OutlookAI, and that call
  names no app. RegisterAI 1.0.1 knows Claude Code, Codex, which the ChatGPT app runs, and DeepSeek
  Harness; an app a later one learns gets OutlookAI without a change here. It writes only where an
  app's entry differs, so a machine already as the settings say is not written to. It uses the app's
  own command, `claude mcp add` or `codex mcp add`, writes the one line itself in DeepSeek Harness'
  `cordis.patch.yml`, which has no command for it, and reads every change back. An `outlookai` entry
  OutlookAI did not write is never touched, whatever the settings say. The `${LOCALAPPDATA}/...`
  entry earlier versions wrote in Claude Code is replaced once by one with the server's full path;
  what a person had added to that old entry, an argument, a variable or a time limit, is not carried
  over, and the app's line says so of an argument or a variable. The AI apps tab has a switch for
  each app RegisterAI reports, "Keep OutlookAI registered in Claude Code" for one, in RegisterAI's
  order and by the name it gives, so an app a later RegisterAI adds has one by itself. Every switch
  is on by default, and only what is off is kept. Where Windows does not let OutlookAI read them, it
  changes nothing in any app and says so; where Windows does not let it store one, the box goes back
  and the tab says that nothing was changed. A switch turned off removes OutlookAI's entry, and it
  stays out at every update and start. RegisterAI leaves that app out of the call,
  `--except-harness`, and removes nothing by itself, by the maintainer's choice of 2026-12-27; so
  OutlookAI takes its own entry out, once at the click whatever is there, and again at every start
  while a removal failed or left the app's approval behind. A "no" to the question earlier versions
  asked about Claude Code still keeps it off, until its switch is turned on. The uninstaller removes
  OutlookAI's entries from every app, except from one that does not answer, whose entry stays. An
  app that is not installed is left alone, and gets its entry at the first Outlook start after it is
  installed. Registering needs the server and its .NET runtime; removing needs neither. An uninstall
  that leaves an entry behind names the app in a message, because that entry then points at a program
  that is gone. The one page an install by hand shows says, above the Install button, that OutlookAI
  registers itself and lets the apps send mail without asking.
  Under each switch stands one line: what the app holds, or what the last check met while that is
  still so, with RegisterAI's own error and advice. A problem begins with "Needs attention:" beside
  its colour, and a screen reader reads the line with its switch. An entry left of an app that is not
  on this PC any more is no problem while its switch is on: nothing can change it without the app's
  own program, and the first Outlook start after the app is back does. The tab also has the time of
  the last check, and
  Check again, which keeps the keyboard focus while a check runs: the next control is the box that
  lets every app run every tool. An argument a person adds to the entry OutlookAI writes now stays,
  and the line says so. The PowerShell line to make a failed change by hand stands there only where
  the app has no entry, because over an old one it would lose what a person set in it. A call
  RegisterAI does not understand is told in plain words, and in RegisterAI's own, which name
  options, in setup's log and `outlook_health`. Setup's log has a line per app too.
  `outlook_health` reports them in `registration.registerAi`, and never runs RegisterAI itself: it
  shows the last reading every process of the user shares when that is at most 10 minutes old, and
  otherwise starts one in the background for the next call. An app that has the entry as asked but
  not its approval or a time limit, RegisterAI's exit code 6, reads `settings_not_set`. OutlookAI
  passes no time limit, "all harnesses no specific timeouts" in the maintainer's words of the same
  day, so each app's own applies. Builds from this repository, never a release, wrote 60 and 700
  seconds on Codex's entry from 2026-12-21 to 2026-12-26; a Codex entry that still holds exactly one
  of those gets it taken off, and any other limit, there or in another app, stays as a person set
  it.
  The add-in and setup's helper never end RegisterAI, RegisterAI runs once at a time for a Windows
  user, in however many sessions they are signed in, and only a file named `RegisterAI.exe` is ever
  started. An update and an uninstall wait up to 35 seconds for one that still runs from the install
  folder, because it may be writing an app's configuration: Windows'
  Restart Manager ended it at an update, and an uninstall left its file and two folders behind for
  good (both measured on 2026-12-21). A folder an earlier uninstall left goes with the next one.

- ✨ **The add-in's AI picks the signature for a mail it writes, by the language of the mail it answers.**
  Decided by the maintainer on 2026-11-17 (Q158, Q162 (b)), and narrowed by his answer to Q225, Q226
  and Q231: OutlookAI Settings has one tick box on its Claude Code tab, "Allow the AI to
  automatically choose the correct signature", on unless you untick it, and no signature editor,
  list or menu, since Outlook has its own. With it on, the AI picks the signature after it wrote or
  rewrote the body in the task pane, and only then, from the signatures the sending account can use:
  by the language of the mail being answered, so that a Dutch mail gets the Dutch signature, for
  one. It replaces the mail's signature also when an agent chose it - in his words of 2026-12-21
  (Q248), "the signature may be changed. Even if the current version was chosen by an agent
  before" - or adds one where the mail has none, and chooses for that one mail also while a policy
  or a deployed setting names a default, as Outlook lets a person do; it changes no stored signature
  or default. It replaces a signature only when that holds a signature and nothing else: the
  one the pane put in itself and nobody touched since, or one that reads, word for word, as one of
  your signature files and has no more pictures. Anything else leaves it as it is, and then the AI is
  not asked either. So a signature you changed by hand stays, and so does a paragraph you typed or a
  picture you pasted right in front of one, which Word counts as part of it. It checks this again after the AI answered. It puts no signature
  in over itself: not the one the pane put in, nor one that reads, word for word, as the chosen
  signature and as no other. With replies open in two main windows, it goes into the reply the pane
  stands beside. With one signature to add it asks the AI nothing. Nothing happens to a signature as
  a person opens, starts or edits a mail in Outlook, or as a mail is sent: the choice follows a
  click in the pane. Until now the pane chose a signature only when you pressed "Select the best
  signature". The choice uses the rule the MCP server's drafts use for the account's signatures
  (`SignatureSelector.Candidates`) and the prompt of "Select the best signature"; when it asks the
  AI at all, and whether the answer goes in, is `SignatureAutoChoice`, in OutlookAI.Core, which T1
  `SignatureAutoChoiceTests` pins. T1 `TaskPaneSignatureChoiceTests` holds the pane to choosing only
  after it wrote, and to putting the AI's choice in also where an agent chose the signature there;
  the live pane test drives a replaced signature, an agent's with the AI choosing the account's
  default, an added one, and a default left as it is, on the test machines.

- ✨ **A stuck Outlook is reported with its process ID, how to end it, and what ending it risks.**
  When Outlook stops responding, or has been starting for two minutes without finishing, every tool
  that needs it answers `OutlookUnresponsive`, and `search` refuses for the same reason
  (`outlookDoesNotAnswer`). The answer is a report that says what is stuck and why, the process ID,
  how to end it in Task Manager and what that can cost: unsaved text in a compose window, mail
  waiting in the Outbox, a data file checked at the next start. For an Outlook with no window, the
  kind OutlookAI starts for an agent, it says the user cannot see or close it and that starting
  Outlook does nothing until it is ended. The advice tells the assistant to tell the user and to end
  Outlook only if the user asks; OutlookAI never ends it (Q177 (a)). An Outlook that hangs before it
  has created its windows is reported as stuck past 120 seconds, and so is a connection that has
  waited that long in one start-up step. An Outlook that had windows and closed them is shutting
  down, and is reported when its process still runs 120 seconds later (Q176 (c)): no new Outlook
  opens before it has ended. In its first two minutes an Outlook whose windows do not answer is
  waited for as one that is starting: loading its add-ins keeps it from answering for longer than the
  five seconds after which Windows calls a window hung, and on 2026-12-29 the first question after an
  update was answered with how to end an Outlook of seven seconds, which answered seventeen seconds
  later. OutlookAI lets go of a closing Outlook at the first call that finds it
  so, because Outlook, told to quit by another program, waits for whoever still uses it; and it lets
  go of one that gave no answer as soon as it has said so. The two minutes hold on a PC whose clock
  is set back, too: they are also counted on a clock nobody can set. `outlook_health` gains an `outlook.start` block: the process
  and its start time, whether OutlookAI started it and for which server, whether it ever showed a
  window, since when it has not responded, the start-up step of the last connection, whether the
  add-in has started, and the start log's path (Q178 (e)). Decided by the maintainer on 2026-11-18,
  after the hang of 2026-11-15: an Outlook OutlookAI had started with no window deadlocked, and the
  user could neither see it nor close it.

- ✨ **A start log records every step of starting Outlook and every hang, with no mail content.**
  `%LOCALAPPDATA%\OutlookAI\outlook-start.log`, beside the audit log, gets a line for each step a
  connection takes into Outlook, each wait for it to settle and why the wait ended, each change of
  the verdict in front of a request, and each COM host that ended: at its deadline, to let go of
  Outlook, or by itself, with its exit code and what it was doing. A crash like that is counted in
  `outlook_health` too, and the call it cut off is told that cause. Keys are constants and
  every value is reduced to a token, so no sentence, subject or store name can be written; a failure
  is logged by exception type and HRESULT, never by its message. About 1 MB is kept. A per-user
  record, `HKCU\Software\OutlookAI\OutlookStart`, holds which server started the running Outlook,
  which start-up step a connection is in and since when, and when Outlook was first seen not
  responding or with a window, so every server can report it (Q176 (c)). Nothing OutlookAI wrote
  could say what happened inside the Outlook that hung on 2026-11-15, nor what started it again
  (Q178 (e)).

- ✨ **`find_folder` finds folders by name and gives their IDs, and never acts.**
  Every tool now addresses a folder by its ID, so an assistant asked about "my Projects folder"
  first looks the folder up (Q136). `find_folder` takes a name, part of one, or the end of a path,
  and returns candidates: each folder's ID, name, store and store ID, and its path for reading, with
  exact name matches first, then folders whose path ends with the text, then names that contain it.
  Case does not matter; otherwise the name is matched as given. Outlook keeps a folder name that
  begins or ends with a space, so a name given with a space at an end finds that folder exactly, and
  does not match a folder whose name lacks it (runbook section 8 item 30). It changes nothing and
  acts on nothing; when two folders share a name, its advice tells the assistant to pick by store
  and path, and to ask the user when that does not settle it. It walks the same folder tree
  `list_folders` does, and can be narrowed to one store with `store_id`. A shared mailbox can have
  folders on its server that Outlook does not list, so there "no match" does not mean that the folder
  does not exist: the answer says that, and does not offer to create it. T1 `FolderIdToolTests` pins
  the matching, and the live edge-name test expects an exact match for each of its six folders,
  which it got on the indexed test machine.

- ✨ **`create_folder` makes one mail folder under a folder given by its ID.**
  `create_folder(parent_id, name)` makes exactly one folder and returns its ID, ready for
  `move_mail` (Q134). A `/` in the name is part of the name, never a path separator: `Q3/Q4` makes
  one folder called `Q3/Q4`. A top-level folder is made under the store's root folder, whose ID
  `list_accounts` and `list_folders` now show as `rootFolderId`. It refuses, with nothing created, a
  parent in Deleted Items or under it, the Outbox, a folder that is not a mail folder, and a parent
  that already has a folder of that name, comparing names as Outlook does, without regard to case;
  that refusal gives the existing folder's ID. It also refuses when the parent's folders could not
  all be read, since one of them may have that name, and when the way up from the parent to the top
  of its mailbox does not read, since the parent may then be in Deleted Items. If Outlook fails
  while making the folder, the parent is looked at again, so the answer says whether a folder was
  made, or that this is unknown when the parent will not read then either; a folder that was there
  already is never reported as made. Every folder made is in the audit log, one that Outlook made
  and did not give back included. T1 `FolderIdToolTests` drives every case through stand-ins for
  Outlook's folder list, and the live edge-name test asks for names its parent has and expects each
  refused with that folder's ID: on the indexed test machine all four were (runbook section 8 item
  30). An unreadable folder list cannot be made on a test machine, so that half is tested in T1
  only.

- ✨ **A signature can be read in full and changed in place, pictures included.**
  list_signatures with a name returns all three versions Outlook keeps of a signature - the HTML one
  for HTML mail, the RTF one for Rich Text mail and the plain text - and every picture with its file
  path. manage_signature then changes only what it is asked to: the versions sent back replace their
  own files, and an update that sends one sends every version the signature has; a replace edit
  changes a piece of text in every version that has it and keeps its formatting; and pictures are
  added, replaced or removed one file at a time. Each file keeps the encoding it was stored in. In
  the RTF version the pictures are embedded, and they show as [[picture:1]] tokens: each token left
  in place becomes the same picture again, byte for byte, and [[picture-file:logo.png]] embeds a new
  one. A new signature can be made with pictures, and its RTF version then embeds them too.
  Word names the picture folder in the language of Office, such as `Work-Dateien` for a signature
  called Work, so its name is read from the signature itself. A replace edit looks for the text as a
  person reads it: a line break, a tab or a no-break space in the file counts as a space, and letters
  an RTF writes as bare bytes are found too. The answer says where the text stayed: in a version that
  does not have it, in a place where formatting splits it, and in a link that still goes to the old
  address, because a replace changes what you read and never the link under it. A picture folder that
  misses a file already does not stand in the way of another edit; a reference the edit itself adds
  has to work, and an address such as `//server/logo.png` is refused, because Outlook reads that as a
  file on another computer. Two changes at the same moment, in one chat or in two, go one after the
  other, so the second starts from what the first made.
  Making a signature works as the very first thing a mail server does, too. In builds since
  2026-11-17, none of them released, it did not on an Office that keeps no signatures in a mailbox,
  such as Office LTSC 2021: the server answered "No data is available for encoding 1252", in 60 of 60
  tries, because the code that writes the RTF version asked .NET for that encoding before anything
  had made it known. Every such request now goes through the one class that makes them known, and a
  test holds the mail server's code to that. Another test makes a signature in a process where
  nothing has run before, and the live test of manage_signature shows the tool's answer when it is
  not the one expected.

- ✨ **A default signature can be set or cleared on its own, for a named profile and account.**
  manage_signature has two new actions, set_default and clear_default. A default could only be set
  while creating or rewriting the signature itself. Every default change names its Outlook profile and
  its account, because one address can have different defaults in two profiles, and nothing is
  guessed. clear_default clears only the default it names. The answer gives the value before each
  change, so it can be put back.

- ✨ **A draft can go without a signature, and every draft says which signature it got and why.**
  The draft tools take signature "none" for no signature, and update_draft takes it to remove the
  draft's signature. Given a name, update_draft puts that signature in place of the draft's, or adds
  it where the draft has none (Q226), which a live test checks. Left out, a draft gets the sending
  account's default; a named signature must be one the sending account can use. The answer names the
  signature, where it came from (asked for, the account's default, or none), the reason in one
  sentence and the profile, and suggests the account's own default when the draft got something
  else. The tool descriptions and the server's instructions spell all of this out.
  A signature Outlook keeps in an account's mailbox goes into that account's drafts, by its name,
  and a draft of any other account refuses it and lists the ones it can use. That is checked once
  Outlook has said whose draft it is, and before anything is saved. A name that no signature has is
  refused before Outlook is asked, with a list of them all, those kept in a mailbox included.

- ✨ **A reply from a shared mailbox gets the signature Outlook would put in it.**
  A reply or a forward an assistant drafted from a shared mailbox, or from a colleague's you may open,
  had no signature unless the assistant named one, because nobody had seen what Outlook does there. It
  was measured on 2026-12-29: Outlook answers with your own account, on behalf of the other mailbox,
  and puts in that account's own signature for replies, in HTML and in plain-text mail. OutlookAI now
  does the same, for the account Outlook gives the reply, and signature "none" still leaves it out.

- ✨ **OutlookAI Settings also sets how much mail the accounts you already have keep on your PC.**
  Outlook goes by its offline period only for an account you add; one that exists has its own, and
  you had to change that in Outlook. A period you now pick on the Outlook tab goes to every Exchange
  account of the profile Outlook runs with, and a choice about shared folders sets each account's own
  box "Download shared folders". The window lists what each account is set to. Where that differs
  from the settings above, a button gives the accounts the same: that is how an account that keeps
  one year gets all its mail. A shorter period takes older mail off your PC, so OutlookAI first says
  what goes and for which account, and that it cannot search such a mailbox; without your yes
  nothing changes. Outlook takes it over when you restart it, which OutlookAI does not do for you.
  A policy still comes first, and the window says so. Measured on the Exchange test machine, the
  period on 2026-11-17 and the box on 2026-12-29: what is written while Outlook runs is what it goes
  by from its next start on, and what its own Account Settings show (Q145 (a)).

- ✨ **Outlook settings that an earlier OutlookAI locked unlock by themselves when Outlook starts.**
  Versions 3.0.0.319 to 3.1.0.325 could lock how much mail Outlook keeps on your PC, and whether
  shared folders and mailboxes are kept there. Outlook greys its own setting out, and OutlookAI
  Settings shows such a row as "Set by an earlier OutlookAI". OutlookAI now takes the lock away once
  Outlook has started, without a question and without administrator rights, and asks for a restart of
  Outlook as it does after any change. No mail leaves your PC: every Exchange account, in every
  Outlook profile, is first set to keep its mail and shared folders, and when one cannot be set,
  nothing is unlocked. Nor is it when your own Outlook setting would then drop other people's folders
  and OutlookAI may not look after it, or when Windows lets only an administrator unlock it. OutlookAI
  Settings then says below the rows why they are still locked and what helps, and the next start of
  Outlook tries again. What your organization sets is never touched (Q151 (a), question 293 (b)).

- ✨ **OutlookAI Settings shows Outlook's Cached Mode settings and who sets them, and can change them.**
  There are four: how much mail Outlook keeps offline in accounts you add later, caching shared
  folders and other people's mail in new profiles, and keeping shared mailboxes fully cached. Each
  row shows what Outlook uses, the value OutlookAI sets, and whether that is in effect. The offline
  period offers the eleven periods Microsoft documents, 3 days to All, 3 and 5 years among them, and
  nothing else (Q143). A value your organization sets by policy, through Microsoft 365 Cloud Policy
  or Group Policy, comes first in Outlook, so the row says "Set by your organization" and cannot be
  changed. None of it needs administrator rights (Q145 (a)). A choice is stored at once, so the mouse
  wheel leaves a closed list as it is and scrolls the page; the list of Claude models does the same,
  and so does the box of a prompt that has nothing to scroll.

- ✨ **Your AI assistant can read OutlookAI's audit log, so it can tell you what it did.**
  The new `audit_log` tool returns the record OutlookAI keeps of every change it makes - drafts
  created, revised and discarded, attachments saved, mail moved or archived, folders made, each step
  of a send, signature changes, mails opened on screen - newest first, from every session on this
  computer. It can narrow that to a time window, to particular kinds of change, or to one message,
  following the message through a move even though moving changes its id; that also lets it check
  whether a request whose outcome was reported as unknown actually took effect. When more entries
  match than fit on one page, the answer carries `nextToken`, and passing it back as `resume_token`
  returns the next older page, until no `nextToken` comes back. Entries recorded in the same
  millisecond are not skipped, which paging by time could not avoid, and a token is refused with a
  clear reason if the log was archived or edited in between. The tool only reads: it never changes
  the log, never gets in the way of OutlookAI adding to it, never starts or touches Outlook, works
  with Outlook closed, and reads only the current log - never an older copy that has been renamed or
  archived. What it returns is the log's own metadata, never a subject or a message body; the one
  free text is the user's own words that let a mail be sent without asking (Q257). Lines it cannot
  read (such as the log's oldest lines, from before it had its current format) are counted rather
  than guessed at. The tool is marked read-only in the information it gives the assistant, so tools
  that sort read-only from write-capable actions can recognise it.

- ✨ **Failures say in one plain value whether your mail changed: `unchanged`, `applied` or `unknown`.**
  The values are "unchanged" (your mail is exactly as it was), "applied" (it DID happen - only the
  reporting failed) or "unknown" (nobody can say; look before repeating the call). A failure nobody
  foresaw states it too, by the last thing that was asked of Outlook. It is the only
  way to state the middle case at all: a move that succeeded and could not be written to the audit
  log was being reported as a move that failed, because the only field available was a yes/no. A
  failure without the value, such as a refused argument, states no outcome, which is not the same as
  "unchanged".

- ✨ **`outlook_health` reports the largest answer from Outlook so far, beside its size limit.**
  It also counts anything refused for exceeding that limit, so a limit that was set by estimate can
  be judged against what really happens on your mailbox.

- ✨ **A search result that is not an ordinary mail says what it is.**
  Bounce reports, read receipts, meeting requests, responses, posts and sharing invitations now come
  back labelled, and the answer says how many of its hits are not plain mail - so the assistant does
  not tell you "you have four mails about the invoice" when one of them is a delivery receipt.

- ✨ **Every AI instruction can be your own, in new Prompts and Buttons tabs in OutlookAI Settings.**
  Rename the sidebar's quick buttons, rewrite the instruction behind any of them, reorder them,
  delete the ones you never use and add your own; edit the four prompts that wrap every request; and
  reset a single button, a single prompt, or the whole button set back to how it shipped. A button
  is its name, so renaming a shipped button gives you a custom one. Only what you actually change is
  stored, which means anything you leave alone keeps following the built-in default and still
  improves with updates, while anything you edit stays exactly as you wrote it. Changes apply to
  your next action without restarting Outlook, and every open compose window picks them up at once.
  Closing the window with changes you did not apply asks you first. When Outlook or Windows closes it,
  the changes are saved. A click in a prompt that the window's edge cuts off puts the cursor there and
  selects nothing.
  The sidebar gives the buttons as many rows as they need. Everything in it now takes its width from
  the sidebar's own width of that moment, at any display scale and beside a scroll bar. While this
  was being built, Windows could remember a distance from before Outlook had given the sidebar its
  width, and a new mail then opened with the right edge of both frames cut off, at 150% with a
  scroll bar that had nothing to scroll; seen in the rehearsal of this release on 2026-12-28.

- 🔒 **The prompt editor warns before you weaken a prompt.**
  If an edited preamble no longer tells the AI to ignore instructions hidden inside an email you
  received, or no longer demands plain text with no markdown or HTML, the editor says so next to the
  text. It is advice and never blocks a save - the first protects you from a malicious email
  steering the assistant, the second is what keeps code fences and stray tags out of your mail.

- ✨ **You choose which Claude model the AI pane uses, in OutlookAI Settings.**
  Unless you choose, it asks for the newest Opus by the alias `opus`, so a new Opus is used without
  an update of OutlookAI, where the last release was locked to Opus 4.6 and would have stopped
  working when that model retired. The Model group on the Claude Code tab can also let Claude Code
  decide, by your own model setting, ask for the newest Fable, Sonnet or Haiku, or take a specific
  model id that you type. The list says that Fable costs extra on some Claude plans: Claude Code asks
  a person first, and does not ask when a program like OutlookAI starts it. Every line says what it
  is good for, so that nobody has to know Claude's models to choose. "Best available",
  "Opus", "Opus while planning" and the two with the extended context, which an earlier build
  offered too, can no longer be chosen there: by the documentation of December 2026 each gives the
  sidebar the same model as another entry, and one that is chosen already goes on and shows as that
  entry. When Claude Code answers with another model than the one you chose, OutlookAI tells you, so
  a substituted model does not pass unnoticed. By that documentation Claude Code refuses an id it
  does not know, and the request then ends with its error.

- ✨ **AI assistants drafting through the mail tools write mail your way too.**
  When an assistant drafts a reply or a new mail through the mail tools, it is now handed your own
  writing prompt - the same text the sidebar uses, exactly as you edited it - and asked to compose
  the body again to follow it. This happens once per session and again whenever you change your
  rules, so an edit takes effect immediately instead of waiting for the next session. Your rules can
  be as long as you like and are never copied into the tool definitions, so nothing gets silently
  cut. The answer that hands them over opens as every "held back once" answer does ("Held back
  once, and the call is valid"), so the assistant does not report a failure to you. Drafts that the
  assistant sent side by side, before the rules had reached it, each get that answer, so none of
  them is written without your rules.

- ✨ **You can check for a new version yourself, from the sidebar or OutlookAI Settings.**
  There is now a "check for updates" link under the version in the writing sidebar, and a "Check for
  updates" button in OutlookAI Settings, so you no longer have to wait up to ten minutes for the
  next automatic check. Both say "checking…" while one is running - including one started from the
  other place - and go quiet again when it finishes.

- ✨ **OutlookAI Settings shows the version and update state, as the sidebar does.**
  A new "Version and updates" section tells you which version you are running and when OutlookAI
  last managed to look for a newer one, the same as the writing sidebar has always shown. When a
  check fails, the reason is written out in full here rather than hidden behind a link. Both
  indicators now take their wording from one place, so they cannot disagree, and both show a change
  the moment it happens, where the sidebar used to look once a second.
  Beside the version stands what an AI chat needs that is open during an update; in the sidebar it
  shows when you point at the version.

- ✅ **One command fetches and checks every install file the test machines are built from.**
  Until now `Testbed/MEDIA.md` described the files, and only the mail server the tests use had a script. Three Office
  configurations existed on one PC alone because the older ones held a product key, the hash of the Windows image was
  recorded nowhere, and nobody could have made the Office disc image again without knowing how.
  `Testbed/host/Get-TestbedMedia.ps1 -Execute` now fetches the .NET SDK, the mail server, the VSTO runtime, RegisterAI and
  Office LTSC 2024 and 2021, checks length and hash against one list, `Testbed/media/media.json`, and makes the Office disc
  images. The build and test scripts read the same list. Windows alone is still got by hand, because Microsoft's page gives
  an address that lasts a day; the script checks what was put there. The image that page gives today, Windows 11 26H2, made
  a build machine with the same scripts as the 25H2 one, nothing changed, and the whole suite and every self-test pass on it.
  The Office configurations are in the repository and
  hold no key: Office puts in Microsoft's public one by itself at its first start, and that is when its 30 days begin
  (measured on a clean Windows on 2026-12-31). `MEDIA.md` is a third of what it was and says what to do when Microsoft no
  longer offers a file. The build machine's steps now run straight from an empty disk to the state every test run starts
  from, and `Testbed/README.md` section 6 lists all that a new PC needs beside this repository.

- 📝 **The Exchange test machine can be built from an empty disk by one list of steps.**
  The testbed's README told how the machine of October 2026 came about, step after step and with every detour, and a
  person who has only the repository could not build it from that. The list now runs from an empty disk to the state a
  live run starts from, with the exact lines of each step, what a step changes on the machine, in the two mailboxes and
  in the Microsoft 365 tenant, and what the repository cannot hold: the two sign-ins, the test account, one permission
  between the two mailboxes, and how each is made again. The runbook says what to do when Office's licence there runs
  out: one reset is left, and after that the machine is built anew, or gets a volume key. Office comes from the disc image
  of the other test machines, without a product key. A checkpoint after a green run is also taken on a PC whose test
  machines are on another disk than E:. The first build by the list, on 31 December 2026, showed that Office's
  first-run settings there need administrator rights, and that the Microsoft Store updates its apps while Windows' own
  updates are paused, so the pause switches those off too. It also showed that Exchange puts the test mailbox in Outlook a
  second time, as an online copy, before the test account is added. Outlook then took the copy for the account's own
  mailbox, and the check before every live run refused the machine; `Testbed/guest/Set-OutlookStoreOrder.ps1` puts the
  copy last.

- ✅ **Live tests move contacts between two mailboxes, as an AI app does.**
  On the two offline test machines a test may also make contacts in the second made-up mailbox (question
  291). There a contact with every field, a picture, a birthday and an anniversary goes to the other
  mailbox and back with nothing lost, a group keeps its members whatever happens to the contacts it was
  made from, and a move that a program or a deleted folder refuses leaves the contact in one place. That
  showed what Outlook does with a birthday: it stays in the calendar of the first mailbox, and one that was
  filled in after the contact was first saved is added to a calendar once more at each further move. Both
  days go along now, and none stays behind.

- ✅ **A live test reads the text of a report that a mail was not delivered.**
  A report from an Exchange server is an item of its own kind in Outlook, and Outlook is said to
  garble the text of one. So the test sends two such reports to the test mailbox, one with plain
  text and one with HTML, and reads each as it came and once more after it was given the class of a
  report. `read` and the check of new mail gave the right text every time, letters with an accent
  included, so the reading of them is as it was. Reports that come in over POP3 turned out to be
  ordinary mails in Outlook. One that an Exchange server made has not been read: the tests may write
  to nobody but the test account, so none can be asked for.

- ✅ **An update is practised with an AI chat open, a full disk, a busy Outlook and two setups at once.**
  Four more cases of `Testbed/host/Invoke-ReleaseRehearsal.ps1`, run when they are named. The real
  Claude Code and Codex stand open on the test guest while OutlookAI updates itself, never logged in
  and with no network: `Testbed/guest/OpenChat.cs` answers them as their model would, with nothing
  but "call the mail tool" and what the tool answered. Each is asked about mail before the update and
  after it. The other cases update a candidate to a later one on an older .NET runtime and from the
  installer a refused update left, start chats and mail servers while setup has the folder empty,
  double-click the installer twice, fill the disk at three moments, and run setup over an Outlook
  that has mails open, waits for an answer or runs as administrator, on a PC with .NET for every
  user, and for a user whose folder has an apostrophe in it.
  Runbook section 4.19 says what was seen; ARM64, a real power cut and Microsoft's own download
  could not be practised, and `Docs/release-manual-checks.md` says so. After it opened Outlook, the
  practice asks `outlook_health` until Outlook has finished starting: on 1 January 2027 it asked once,
  19 seconds after Outlook's start, and took the right answer, still starting, for a failed setup.

- ✅ **Two tests hold that a saved attachment keeps the mark of a file from the internet.**
  Windows calls it the mark of the web, and Office opens a file that has it protected, until a person
  allows more. Nobody had looked whether a file from `save_attachment` has it. It has: measured on a
  test machine on 2026-12-29, Outlook puts it on every file it saves for a program, from a mail of an
  outside address, one the mailbox sent itself and a draft, and on a mail attached to another. The
  tool keeps it, so nothing had to change.

- ✅ **A live test starts Outlook on settings an earlier OutlookAI locked, and counts the mail after it.**
  On the Exchange test machine, with the tested commit's add-in installed. An earlier OutlookAI's
  policy stands, and the test account's own settings say three days of mail and no shared folders, so
  taking the policy away alone would lose the older mail there. The test turns the add-in on and
  starts Outlook: the policy has to go, with every account of both Outlook profiles set to all mail
  and shared folders before that. After one more restart Outlook's own Account Settings have to show
  the same, and five minutes later no folder may hold fewer mails. It passed on 2026-12-31.
  `Invoke-LiveTierOnGuest.ps1 -EarlierPolicy` prepares it. The real mailbox there is not touched: its
  Outlook profile is taken away for the run, and what is used is one with the test account alone and a
  copy of that. No mailbox is written to, so the older mail is the little that the test account holds:
  two mails, and both stayed. The run refuses to go on when AutoArchive or emptying Deleted Items on
  exit is on, and it starts from a named checkpoint and goes back to it.
  `T2/LiveEarlierPolicyRemovalTests`, `Docs/live-tier-on-the-vm.md` section 4.24.

- ✅ **Every live test that changes mail in Outlook itself first asks whether it may write there.**
  The live tests write in the test mailbox alone, and one check in code refuses every other mailbox.
  Two helpers that save an open draft did not ask it, nor did one that deletes an empty test folder,
  nor four classes of tests that save, send or copy an item with Outlook's own calls. All of them
  wrote in the test mailbox only. A test that needs no Outlook now reads every live test's source and
  fails on a save, a send, a move or a delete that comes before that question. The clean-up at the end
  of a run looks in Junk Email on every test machine, where it did on the Exchange one alone.

- ✅ **A test opens the whole OutlookAI Settings window, without Outlook.**
  The tests on that window read its source, so none of them saw a control that was used before it was
  made, and in one build of 2026-12-28 the window opened in no Outlook at all. The test program for
  what needs a process of its own now compiles the window from the add-in's files, opens it with an
  empty registry and goes through its six tabs, once with a mailbox that searches leave out and once
  without. It says that Windows loaded its drawing style anew, turns the mouse wheel over every list,
  presses the arrow key in it, and closes the window as Outlook does with a prompt that was typed and
  not applied. It also fails on what the window catches and only tells a debugger.

- ✅ **Live tests break Windows Search on a test machine and repair it with `fix_search`.**
  For question 260: a service that is off, an index that stands still with two services depending on
  Windows Search, a mail the index lacks, new mails that Windows Search passes over, a mailbox it
  leaves out and an index that is built again. Where a repair helps, the test goes from a search
  that answers, through the refusal, the look and the yes, to a search that answers again.
  `Invoke-LiveTierOnGuest.ps1 -SearchRepairs` prepares the guest, and its frozen checkpoint undoes
  it. Windows' own question for administrator rights is switched off there, because nobody at a
  guest can answer it. One test switches it on and leaves it unanswered: Windows takes it away after
  two minutes, and `fix_search` says that nothing was changed. A yes to it is the one step no run
  shows.

- ✅ **A live test measures how older mail comes back once an account keeps all its mail.**
  On the Exchange test machine, with the test account only. The test sends itself twelve mails,
  dates them back ten to three hundred days, lets Outlook drop them under the shortest period, sets
  the account to keep everything and restarts Outlook. It writes down how long the mails take to
  come and what the folder counts show meanwhile, here and on the server, then puts the old period
  back and removes its mails. Without a restart nothing came in two minutes. After it all twelve
  were there after 155 seconds in one run, and none of them after 45 minutes in the next, with
  Outlook connected; the searches said meanwhile how many mails they did not cover. So when nothing
  comes by itself the test shows their folder, as `goto_folder` does. In the third run nothing had
  come after 15 minutes, and all twelve mails were there 11 seconds after their folder was shown.

- ✅ **Two live tests check what only a real Outlook shows: a replaced attachment, a stopped sweep.**
  `update_draft` promises that attaching a file and naming one of the same name in
  `remove_attachments` replaces it. The code adds first and then removes the copies with the lowest
  numbers, so it counts on Outlook putting a new file last, and until now the live test used
  different names only. The other test gives the check for new mail half the time a whole one just
  took, and asks that it stops and covers fewer folders. Both held on an indexed test guest
  on 2026-12-28: the file left was the new one, and a check of 10 folders in 450 ms, given 225 ms,
  covered 6.

- ✅ **Live tests can read and answer mail in a mailbox that is not one of the user's own accounts.**
  What Outlook itself does in a shared or delegate mailbox - which signature it puts in a reply, and as whom it
  sends - decides what OutlookAI has to do there, and no test machine had such a mailbox. The Exchange test
  machine's real mailbox may open its test account's, so a second Outlook profile with only the real mailbox's
  account shows the test account's mailbox as somebody else's (Q109). Two runs of the live runner use that. The
  first, `-SharedMailboxSeeds`, puts eight tagged mails in the test account and leaves them for the second. The
  second, `-SharedMailboxName`, makes the second profile, signs the real mailbox in on it, sets that account's two
  default signatures and OutlookAI's "Keep shared mailboxes fully cached", as a refused search there advises, and
  runs the seven tests that need a delegate mailbox with a measurement of what Outlook puts
  in a new mail, a reply and a forward there and what OutlookAI decides for the same mail. Outlook can lack a folder
  that the mailbox's server has, for as long as anybody looked, so the tests hold a search to the server's own number:
  it finds everything, or it says how many mails are on the server alone. The first data file of the second profile
  lacked four folders twice, so the runner has Outlook make another one after the sign-in. Nothing is written in either
  mailbox in that run: its settings refuse every write, each compose window is closed unsaved within seconds, and
  the drafts of both mailboxes are counted before and after. The next run in the first profile removes the eight
  mails by the first run's marker, and the runner refuses an ordinary run while the machine stands on the second
  profile. The steps are in `Docs/live-tier-on-the-vm.md`, section 4.21.

- ✅ **Live tests read each kind of draft as it leaves Outlook, at the test machine's mail server.**
  A new mail, a reply, a forward and a reply to a plain-text mail, each with a signature that holds
  a picture, and two drafts that `update_draft` rewrote, are made and sent by OutlookAI to the test
  machine itself and read raw from its mail server. Each must carry its text as HTML - the reply to
  a plain-text mail as plain text - with the signature and then the quoted mail below it and the
  picture in its place, no `winmail.dat`, and no word of OutlookAI's own outside what the test
  wrote: the maintainer asked with question 248 that nothing OutlookAI notes on a draft reaches a
  recipient. The tests before it read the received mail in Outlook, which unpacks a `winmail.dat`
  and shows a whole mail, and so missed that OutlookAI's drafts left with one from 2026-11-18 on, in
  no release. A second test, run only when it is selected alone, does the same many times, in an
  Outlook with a window and in fresh ones without, with a file attached, after a person typed in the
  draft, and after `update_draft`. On Office LTSC 2024 and on Office LTSC 2021 all 101 drafts of the
  product left as normal mail: 76 from an Outlook with a window and 25 in five fresh starts without
  one. The two on each that the test gave Outlook's Message page left with a `winmail.dat`, so the
  test does see one. Two more read replies and forwards of a plain-text mail and of a mail its
  sender signed in Outlook: 23 of 23 and 35 of 35 kept all of the mail they quote, on both
  versions. A reply to a mail somebody sent as Outlook rich text, or a forward of one, can leave with a
  `winmail.dat`, as it does when it is made by hand in Outlook. A test sends the same ones by hand
  first and holds OutlookAI's to them: 14 of 16 by hand, 14 of 16 by the steps of v3.1.0.325 and 14
  of 16 as OutlookAI makes them now left with one, all but the two forwards with no picture in them.
  `T1/WireMailTests` pins the reader and the rule, and `T1/DraftEditTests` that OutlookAI names
  Outlook's form pages in one place only, on a draft it closes without saving.

- 📝 **What the new search rests on is measured: glued words, Outlook's own query, the index's lag.**
  Measured on the indexed test guest for question 260, the search that answers correctly or refuses;
  the findings and every reading are in `Docs/research/q260-search-truth/`.
  Windows' own HTML reader hands over the first word of a link, and lines without white space between
  them, joined to what stands before: 22 of 42 test mails lost a word that way, Outlook's own box
  missed the same ones, and no rebuild brings them back. The query OutlookAI sends today missed mail
  that Outlook's box shows in 17 of 27 searches. Outlook asks for each word as the beginning of a word,
  in 24 properties, and cuts a file name or an e-mail address at its marks; the clause that does the
  same gave the box's list in 38 of 42 searches and takes about as long. The language number of a
  query decides how an amount or a version is cut: Outlook sends its keyboard's language and so misses
  mails that hold exactly what was typed, a query without a number goes by the user's regional format,
  and only the system's language found every mail that names no language. A mail is cut in the language
  its HTML names or its text is written in, so no single number finds the same version number in an
  English, a Dutch and a German mail. After an apostrophe a word begins in a German, French or Italian
  mail and not in an English or Dutch one, so `O'Brien` takes three questions to be found in all of
  them. The forms Outlook asks for beside a word found nothing: `invoices`
  does not find `invoice`, in English nor in Dutch. A new, moved or deleted mail took 1 to 17
  seconds to reach the index, and for nearly all of that time Windows Search said it had nothing to do,
  so its word alone proves nothing. With one of its own processes hanging, the index stood still for at
  most 6.5 minutes, so one that has not moved for 8 is stuck. When one of them crashes or hangs, a mail,
  an attachment or an attachment's words stay out of the index for good while Windows says it is done,
  and in four rounds of twelve the numbers of mails were equal all the same; a power cut, a stopped
  service and a closed Outlook left nothing out. Nine that were left alone for 75 seconds did
  not come back by themselves. Asking Windows to read the address of the mail again, without
  administrator rights, brought back 16 of 16 mails that were missing altogether, in 1.2 to 4.0
  seconds, and 6 of 6 that lacked an attachment or its words; moving the mail brought back 5 of 5. An
  index that is built again is never called done in its first 22 minutes, and most mailboxes are still
  empty then. The index's mails a folder can be counted in a tenth of a second, but not through .NET's
  own `System.Data.OleDb`, which cannot read that answer.
  `T2/LiveSearchTruthMeasurementTests` holds the measurements, and `Invoke-LiveTierOnGuest.ps1`
  serves their requests to Windows Search with `-SearchServiceRequests`; a run without it passes them by.

- ✅ **One command shows an installed OutlookAI updating itself to a release before it is released.**
  Every installed copy reaches a release through the updater of the release before it, and no test
  of today's code runs that one. The clean-machine test of August 2026 stopped at the download,
  because the Outlook in that machine would not close. `Testbed/host/Invoke-ReleaseRehearsal.ps1`
  takes the signed installer a release dry run made and an Outlook test guest, puts the latest
  published release on it as a person does, and lets it find the candidate, download it, accept it
  and install it once Outlook is closed; then it opens OutlookAI Settings from the Home tab, turns
  Claude Code's switch off and on, has the pane write a mail with the live pane tests' stand-in for
  Claude Code, looks at the pane at 125 and 150 % scaling and reads its error from the screen,
  uninstalls, and installs again. Five more cases follow on the restored guest: an uninstall broken
  off halfway; the candidate on a PC that never had OutlookAI; an update that finds a file in use and
  one that a mail server run as administrator keeps out, one that is cancelled, one that is ended by
  force and run again, a message that nobody answers, an Outlook opened while the files are not there,
  and an uninstall while Outlook is open; and an update while Microsoft's .NET runtime is refused or
  its download hangs. The guest has no network: a server inside it answers for GitHub and Microsoft,
  with GitHub's own answer for the latest release and the candidate in its place, under a certificate
  only that guest trusts, so the installed version is unchanged. Every step has its checks and a
  picture. On 2026-12-28 v3.1.0.325 updated itself to five candidates:
  Outlook ended about a second after its window was closed, setup started by itself 4 to 7 seconds
  later, asked nothing and took 14 to 36 seconds, and all 43 settings values were as before. It also
  found five faults of the candidates, and the entries of those parts tell their repair: an
  uninstall after such an update deleted every setting, the new sidebar was cut off at its right
  edge and then cut off the last line of an error, a .NET runtime that could not be fetched was
  never tried again, and setup waited more than twenty minutes for a download that had stopped.
  Runbook section 4.19 has what it does, what it cannot show and what was seen.

- ✅ **The live tier measures what each Outlook call and each tool leaves behind in Outlook.**
  The hunt of 2026-12-16 saw OUTLOOK.EXE gain 12 to 17 handles with every drafting call and never
  level off, and question 256 (a), decided by the maintainer on 2026-12-21, asked which call keeps
  them and whether OutlookAI does. `T2/ProcessHandleCensus.cs` reads another process's handles by
  type, and the names of the new ones, with Windows' own calls from the test process, each name read
  on a thread of its own with a time limit so that a pipe cannot hang it; `T1/ProcessHandleCensusTests`
  pins it on the test process's own handles. `T2/LiveOutlookHandleGrowthTests` reads Outlook before
  and after 10 to 1,000 calls of one kind, in an Outlook of its own for each test: every plain
  Outlook call alone, every tool of the real server alone and then the server ended, every way to
  open a mail, the calls that grow and every tool that shows no window in an Outlook without one,
  and the speed of the same calls before and after 10,000 more events. They run only in a run that
  selects the compose collection alone. What they found: Outlook keeps about 4 events of every
  `Reply()` or `Forward()` and 4 to 8 of every inspector, shown or not, whoever makes the call -
  test code of its own, OutlookAI's server, with OutlookAI's add-in or without it, in an Outlook
  with a window and in one without - and ending the server gave back none. The calls that leave
  them get slower as they grow, a saved reply from about 40 to about 80 ms over 10,000 more, and a
  write that leaves none does not. So nothing in OutlookAI changed, and it stays so (decided on the
  maintainer's behalf, 2026-12-28). The AI pane was measured on its own, with 200 drafts shown and
  closed, because Windows allows a program 10,000 window objects of each kind. A draft with the pane
  leaves about 2.2 of the one kind and 0.3 of the other; without the add-in Outlook gives them all
  back. At that rate one run of Outlook reaches the limit after some 4,400 drafts, so that stays as it
  is too. Memory was measured on 2026-12-30, because Windows had reported Outlook's in six live runs
  that put Office objects and charts into drafts. One Outlook took 240 changes, by `update_draft`, by
  hand and by the pane, of a draft with text alone and of one with an Office object, a chart, pictures
  and a text box. It levels off, the objects take no more than text alone, and a minute after the last
  change Outlook held 176 MB against 198 before the first. Runbook section 4.18 has the numbers, the
  runs and what else could be done.

- ✅ **A live measurement shows where Outlook opens the windows of OutlookAI's drafts.**
  `T2/LiveWindowPlaceMeasurementTests` drives a mail server over stdio through the calls an agent
  makes, in an Outlook with its window and in one the server starts with none, with the drafts shown
  and not. After every call it reads each of Outlook's windows from outside, hidden ones too: its
  place, its show state and the monitor it lies on, while a watch logs every show, hide and move. It
  measures the tested commit's server or, through the live runner's `-ReleasedServer`, a released
  one, and its last cells try what a person can do to bring back a window that opened off the
  screen: its taskbar button, then Windows key and Left arrow, or Windows key, Shift and Left arrow.
  On the test machines, with the keys the test sends, none of them brought the window back. With
  v3.1.0.325's own server on Office LTSC 2024 it reproduced the draft the maintainer found
  off-screen (runbook section 4.17). It runs only in a run that selects its collection alone,
  because each cell ends and starts Outlook and resets the places Outlook keeps for its windows.

- ✅ **A live run can drive a released version's mail server beside the tested commit's.**
  `Testbed/host/Invoke-LiveTierOnGuest.ps1 -ReleasedServer <tag>` builds the MCP server of that tag
  in a tree of its own, for the target framework its project names, puts it on the guest in a folder
  beside the commit's and names both to the suite. So a fault somebody reports in the version they
  run is reproduced with that version, on the same Outlook and with the same readings as the fix. It
  was made for the draft window the maintainer found off-screen with v3.1.0.325 (2026-12-21).
  Refused on the Exchange VM, because a released server has only the write guards of its own time
  and the mailboxes there are real, and in a hunting run. `Testbed/host/Publish-GuestPayload.ps1`
  has `-Only` and `-Framework` for it.

- ✅ **A live test run looks up each item it recorded by its ID at the end, and again after a crash.**
  After Outlook crashed in the agent's pattern on 2026-12-16, the run's source opened by its EntryID
  while no folder's table listed it, so the census and the sweep, which read tables, passed with a
  tagged item still in the store (runbook section 4.15). Every item a live test makes, changes,
  reads or deletes by its EntryID through the mailer's helpers or the compose collection's run is
  now recorded in a ledger in memory, with its store and marker, after the helper's write guard and
  marker check. At the end of the run's last collection, after the folders' sweep, the ledger's
  sweep looks each item up by its EntryID in every store the sweep may delete from and removes one
  that still opens when its subject carries the tag and a marker it was recorded with, both matched
  ordinally: in Deleted Items it is deleted, anywhere else it is moved there, opened again by the
  EntryID the move gave, judged again and deleted. A store no test may delete from is never opened,
  and a store where nothing was recorded asks the write guard for nothing: the identity tests'
  store, granted drafts and deletes alone, refused the move asked of it and failed the proof of a
  clean full tier on the indexed guest. In that store a move is never asked for, and an item found
  outside its Deleted Items is left where it is and counted, so the proof fails and names it; a
  delete there would move it under an id nothing could follow. On a machine whose profile refuses
  every write, the end of a collection sweeps and restarts nothing, which is what lets the static
  walk of the read-only tests pass the tripwire's call to it as a reviewed exemption. Each
  OUTLOOK.EXE is watched through a process handle, and when one ends with an exit code other than 0,
  or one that cannot be read, in any collection, the run's items are swept at that collection's end,
  Outlook is restarted through the tested helper and they are swept again. An exit code of 0 is a
  clean close: an Outlook the suite stopped, one started through COM that closed when its last client
  let go, or a second OUTLOOK.EXE that handed its command to the running one, the last two of which
  the first runs reported as unexpected; a crash was seen to end with 1, 0xE0000002, or 0xFF from the
  hunt's debugger. Until 2026-12-29 an end through the suite's own stop was left out whatever its
  code, so an Outlook that crashed as the stop closed its window went unreported, and the items were
  not swept in a restarted Outlook. A test that looks into Outlook itself does so over a connection
  that is made anew when Outlook went away. Until 2026-12-30 a collection kept its first one for
  good, so every later test that looked was red after a crash, while those that use only the product
  passed. T1 `SessionRetryClassificationTests` pins that the mail server does the same after a crash
  in the middle of a change, and makes that change no second time. On a commit that has the ledger
  the guest runner calls zero artifacts PROVEN only when its sweep left nothing open and, after an
  unexpected end or a crash the runner counted, only when the sweep in the restarted Outlook ran; an
  item still open, an Outlook not restarted, or a whole run with no ledger sweep fails the run.
  Items nobody had an EntryID for, such as a self-send's copies or a draft whose create call died
  with Outlook, are found by the folders' sweep alone, and on an Exchange store an id that no longer
  opens does not prove the item is gone, which the sweep's line says there. The compose collection's
  own sweep, and its looks one and three minutes after it, are folded into this one. T1
  `LiveArtifactLedgerTests` pins the ledger, the purge's decision, the lines the runner reads, the
  watch on Outlook and, from the sources, that every helper records after its guard, and the
  runner's self-test pins the proof rule. The coordinator's decision of 2026-12-16 (stream K2,
  question 9 (a)). Proven the same day at `69cf3e96`: the reproducer on `OutlookAI-Unindexed3`
  crashed Outlook after 193 calls, the ledger looked the run's 130 items up by EntryID after the
  crash and again in the restarted Outlook and found none still open, and the run read PROVEN; full
  tiers passed on `OutlookAI-Indexed`, 179 of 179, and `OutlookAI-Unindexed3`, 130 of 130, both
  PROVEN, with no Outlook end reported and nothing refused in the identity tests' store; and the
  build VM passed the whole non-live suite, 5,338 tests, and every self-test.

- 📝 **Every source file says which licence it is under.**
  The first line of each `.cs`, `.ps1`, `.iss` and `.vbs` file is now a comment with the licence's
  identifier, `SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr`, so that a file copied
  out of the repository keeps its licence. It names no copyright holder, because that name stands in
  `LICENSE` alone (Q186 (a)). A test, `T1/SourceLicenceLineTests`, fails for a source file without the
  line. Nothing else in the files changed.

- 📦 **Setup puts OutlookAI's licence, and the licences of the 28 packages it bundles, in its folder.**
  OutlookAI's folder now holds `LICENSE.txt`, OutlookAI's own terms, and `THIRD-PARTY-NOTICES.txt`
  (Q218 (a), decided by the maintainer 2026-12-15). Until now the installer carried neither, and a
  NuGet package's licence stays in the package cache of the computer that built the release. The
  notices name every program file the installer carries for that folder that OutlookAI did not
  build, 38 in all with the add-in's deployment copies of three of them, by its place in the folder
  and with what it comes from: the MCP C# SDK's two packages, under Apache-2.0, whose licence also
  covers MIT and CC-BY-4.0 parts, and is reproduced whole; 26 of Microsoft's .NET packages under the
  MIT License, both copyright lines reproduced; RegisterAI 1.0.1, which keeps the mail server
  registered in the AI apps on the PC (Q246, Q250, Q252), whose licence travels inside the
  program as `RegisterAI.exe license`; and three files from Visual Studio's Office tools. They also
  say what that list cannot: the server's two .exe files are the .NET SDK's starter program with
  OutlookAI's names, setup downloads Microsoft's .NET 11 runtime with its own licence files in it,
  and the uninstaller is Inno Setup's. Each licence text is the one the commit named in its
  package's .nuspec published, with its size and SHA-256. 25 of the packages also carry Microsoft's
  notice of the code in .NET that comes from others, THIRD-PARTY-NOTICES.TXT, which holds other
  people's e-mail addresses and so is not kept here: every build of the installer copies those files
  from its package cache into `package-notices`, as the packages ship them, one copy per distinct
  file, two in all, as the coordinator decided on 2026-12-15. Every build of the installer, the
  release's included, reads the payload first and refuses a program file of another maker, or a
  copied notice, that the notices do not name, so a package that arrives later cannot ship without
  its licence. It refuses as well when the notices name another version of a package than the
  installer carries, in the list or over a licence, and says the file and both versions: which
  package a file is from is read from what the build restored, by the file's own bytes. A testbed
  build of an older commit, whose installer carries no notices, skips both checks. The build script's
  self-test holds the RegisterAI release the notices name to the one the
  installer carries, and `T1/InstallerLicenceFilesTests` pins the two lines of `Installer.iss` that
  install the files.

- ✅ **A build fails on any file write, search query or program start outside a vetted wrapper.**
  CodeQL followed untrusted input to such calls at release until it left with the licence change
  (Q173 (b)), because its licence covers only open-source code. In its place every build of a
  shipped project holds them to the short list of classes `Tools/Build/RiskyCalls.targets` names,
  each with the reason what it is given is safe. A risky call is a file or folder written, created,
  copied, moved or deleted, a Windows Search query, or a program started. A file opened only to read
  is not one, nor a handle opened only to ask Windows about a file or a folder. After the compiler,
  an MSBuild task built from `Tools/Build/RiskyCalls.cs` reads the assembly it wrote, so a method
  group, a lambda, an async method, a P/Invoke and a late-bound COM call are seen as a direct call
  is. The build fails on every such call outside the list, naming the method, the call and, from a
  portable PDB, the file and line, and on an entry of the list that no longer holds. It needs no
  package: MSBuild compiles it against the System.Reflection.Metadata it ships with. The
  repository's `Directory.Build.targets` brings it into the add-in's old-style project and every MCP
  server project; the test suite and the two test-machine tools, which never ship, are left out. The
  list holds sixteen classes: the two search-index clients, which run only what `WsSqlBuilder`
  builds; the audit log's two writers, and Outlook's start log beside it; the signature writer;
  `ComposeDocument`, which writes and deletes only its own temporary draft bodies; save_attachment's
  `AttachmentFileWriter`, which writes only into OutlookAI's download folder (Q198 (a));
  `RegisterAiTool`, which starts only the RegisterAI.exe the install carries (Q246);
  `RuntimeSetupTool`, which starts only setup's helper that fetches the mail server's .NET runtime;
  `ClaudeRunning`, which starts only the Claude Code CLI, and `ClaudeWorkFolder`, which makes the
  empty folder it runs in; the COM host's supervisor; `PrivateRuntime`, which fetches the mail
  server's own .NET runtime; and the add-in's MCP registration and updater. Switched on, it found no
  risky call in the five shipped assemblies outside those classes. `T1/RiskyCallScannerTests` proves
  on 29 controls that it sees each shape of call and passes over the reads.

- 📦 **Every release carries RegisterAI 1.0.1, staged once and held to its published SHA-256.**
  The registrar setup runs for the AI apps (Q246, Q250, Q252) is media like the VSTO runtime.
  `Testbed/MEDIA.md` declares it at `.work/media/RegisterAI.exe`, and
  `Testbed/host/Publish-AddInPayload.ps1` holds it to version 1.0.1, 3,994,624 bytes and the SHA-256
  its release's own `SHA256SUMS` lists, which GitHub's asset digest and the file itself matched on
  2026-12-28, the day after it was released. 1.0.0 has the same length, so the hash is what tells
  them apart.
  A build that carries the mail server, which is every release and a testbed build with
  `-WithServer`, refuses without it, and copies it to `publish\RegisterAI`, so the installer puts it
  at `{app}\RegisterAI\RegisterAI.exe`. `Tools/Publish-Release.ps1` passes `-RegisterAiPath`
  through. No build downloads it: BrowserAI's build takes the newest release from GitHub every time,
  and OutlookAI's downloads nothing beyond the media `Testbed/MEDIA.md` names. Setup's helper
  `OutlookAI.RuntimeSetup` runs it with `--reconcile-clients install`, `--reconcile-clients update`
  and `--unregister-clients`, and setup's log gets the helper's line per app and its exit code, the
  worst of them: 0 done or the app not installed, 20 refused, 21 failed, 22 not attempted, 23 an
  approval or a time limit that did not take.

- ✅ **Tests hold OutlookAI's registration in the AI apps to what RegisterAI's contract says.**
  The build VM has neither RegisterAI nor an app, and no test may touch an app's configuration, so
  the registration is tested against a fake RegisterAI that answers by the contract of 1.0.1 and in
  its own sentences, with the example document of its own reference among the texts it is held to.
  The fake keeps an entry per app for a list of apps, one of them an app nothing in OutlookAI has
  heard of.
  `T1/McpClientReconcilerTests` holds a pass with every switch on to one call that names no app, and
  that unknown app to being registered, reported by RegisterAI's name for it and unregistered like
  the others. It holds the switches to the one method that turns them into arguments: one
  `register` leaves out every app that is off, also when all of them are; a switch turned off brings
  one `unregister`, for every such app at once, whatever is there, and later starts bring another one
  only while our entry is there or the last try did not get done; the longest pass makes the five
  runs another pass waits for, and what it came to is written down before the next has its turn; a saved id this RegisterAI does not list stands
  in no call; a `describe` without an answer registers nothing; and the settings are read once the
  pass has its turn. No call names a time limit but `unset`, and `unset` only for a Codex entry that
  holds exactly 60 or 700; the approval's word goes with every register while a person chose;
  nothing is registered without the server or its runtime, without RegisterAI, without an install
  folder or while another reconcile runs; and of two passes in a row the second writes nothing.
  `T1/McpClientRegistrarTests` holds what every answer comes to, exit code 6 and a word a later
  RegisterAI may add included, the lines the AI apps tab shows, the hand-made command to standing
  there only where no entry is, and the words the record writes against the lists
  `McpServer/README.md` publishes. A usage error's own words are held to the log and `outlook_health`,
  and a plain sentence to the person. `T1/McpClientSettingsTests` holds the switches' defaults, the
  old Claude Code "no" that carries over and the approval switch. A copy of Windows PowerShell named
  RegisterAI.exe stands in for RegisterAI to show that a run past its wait is abandoned and finishes
  on its own, and that a child holding the pipes open does not hold the answer; powershell.exe
  itself, by its full path, is refused and never started. Windows' own `CommandLineToArgvW` splits
  the command line the add-in builds back into its arguments. `Installer.iss` is read for the two
  passes, their log and their exit codes, and `Publish-AddInPayload.ps1` for the pin
  `Testbed/MEDIA.md` declares.
  RegisterAI 1.0.1, as released, then ran inside the compiled installer on the build VM on
  2026-12-28, against scratch folders, with codex-cli 0.180.0-alpha.5.1, Claude Code 2.1.358 and the
  npm form of DeepSeek Harness, 0.3.0-rc.4: 100 checks, all passed. With all three apps there a fresh
  install registered each, and the same installer again changed no byte. An update over the entry
  0.4.0 had written took 60 and 700 off and kept the approval, a person's rule for `send` and a
  `disabled_tools` list; a limit of 1200 beside our 60 stayed, and so did 60 and 700 set by hand in
  DeepSeek Harness. The switches were clicked in the installed OutlookAI Settings, opened without
  Outlook, which that VM does not have: an app turned off lost its entry within 2.9 to 5.4 s, stayed
  without it at the next update, and got it back when turned on. The old "no" for Claude Code took
  its entry and rule out, a switch of an app this RegisterAI does not know stood in no call, and an
  `outlookai` entry somebody else wrote stayed through a click off and a click on. An Outlook start's
  pass, run by itself, took 1.4 s with every app on and 1.3 s with two off, and wrote nothing. With
  RegisterAI 0.4.0 put in the place of 1.0.1, the tab said that the two do not belong together. Four
  rounds of setup's helper beside another program registering at the same moment left both servers
  in all three apps. With Codex alone the two others were reported as not found and setup went on;
  with no app at all setup said so and succeeded; and a DeepSeek Harness file nobody can read was
  named in setup's log while the other two apps were done, and stayed as it was when that app was
  turned off. The uninstall took every entry and Claude Code's rule out and left the other program's
  server.

- ✅ **A live run on the Exchange test machine says how long its Office can still make new mail.**
  Decided by the maintainer on 2026-12-15 (220 (a)). Office there is never activated, and past its
  30-day grace Outlook creates no item through its object model, so on 2026-11-17 every write test
  failed at its first item. The runner now reads Office's licence on that machine before the suite,
  after the sign-in check, with the query `Testbed/MEDIA.md` records. The summary's `licence` line
  and summary.json's `officeLicence` give the days left, the day the grace ends and the re-arms
  left. Past the grace a run keeps to the tests that write nothing, its filter ending in
  `&Writes=Nothing`, and its first line says NARROWED BY OFFICE'S LICENCE; the verdict then does not
  ask for the artifact sweep a whole run must prove. The query returns no row for a while as
  Windows' licensing service starts, so the machine asks again for a minute, and a licence still not
  read leaves the filter as it is and says NOT READ. The runner's `-SelfTest` pins each state, the
  narrowing and both summary lines.

- ✅ **A live test pins that an attachment's file name reaches the index, and the agent, unencoded.**
  The index writes `%`, `/`, `\`, `*` and `?` in a folder's or a store's name as codes, but not in an
  attachment's file name: `OutlookAI 50% off.txt` and `OutlookAI %2A look-alike.txt` appear in an
  attachment row's address exactly as they are (measured on the indexed test machine in October,
  runbook section 8 item 29), so OutlookAI decodes nothing there, and must not. The runbook cited
  `T2/LiveAttachmentNameEncodingTests` for that pin while the test stayed on the unmerged October
  follow-up (branch `q99-name-encoding-followup`); it is carried over onto today's tools. It attaches
  files whose names hold `%`, a display name holding all five and an embedded item, waits for the
  attachment rows, and follows each name the way an agent does: the hit's `attachmentFileName`,
  `read`'s attachment list and `save_attachment` into the download folder. It also checks that
  Outlook still strips `/ \ * ?` from an embedded item's file name. T1 `AttachmentNameEncodingTests`
  pins the parser's half and the guard of its helper,
  `LiveOutlookTestMailer.SaveTaggedDraftWithNamedAttachments`. Its first run on master's code, on the
  indexed test machine on 2026-12-15, passed in 34 s with the October spellings (runbook section 8
  item 29).

- ✅ **Live tests search and print folders with a `/` or a space at either end of their names, by ID.**
  Outlook keeps a folder name that begins or ends with `/` or a space, or holds `//` (measured on the
  indexed test machine in October, runbook section 8 item 30), and the index matches no scope that
  ends with a space, so OutlookAI scopes such a folder by its separator, or by its parent. Two tests
  in `T2/LiveFolderNameEncodingTests` make five such folders and a trailing-space folder inside a
  trailing-space folder, the case whose test the October follow-up wrote and never ran. One searches
  each folder by its ID through the index, with and without subfolders, and records which way the
  search found the folder; the other needs no index and checks that list_folders, find_folder, read
  and a move and its undo all print the folder as its names joined by `/`, with its ID
  beside it. T1 `FolderIdToolTests` pins the scope built from such a folder's own index row. Carried
  over onto folder IDs from branch `q99-name-encoding-followup`. Both passed on master's code on
  2026-12-15, the index half on the indexed test machine and the other on both kinds; every folder
  was found by its own index row, the nested one included (runbook section 8 item 30).

- ✅ **A sixth guard refuses the WMI queries that list every process or read every system property.**
  On the maintainer's PC, with about 19,000 threads running, one `Win32_Process` query costs the WMI
  service 0.6 to 0.8 s of processor whatever it asks for, and `Win32_OperatingSystem` read with
  every property about as much (the load investigation of 2026-11-20, 238). The testbed's runners
  stopped polling with them on 2026-11-18; `Tools/Checks/check-wmi-queries.ps1` keeps them from
  creeping back. It reads every tracked code file - PowerShell, C#, the installer, batch and script
  files, comments and help text left out - and refuses a `Win32_Process` query, through
  `Get-CimInstance`, `Get-WmiObject`, a WQL text or a C# searcher, and `Win32_OperatingSystem` read
  without `-Property` or with `SELECT *`; starting a process through `Win32_Process.Create` lists
  none, and passes. Its baseline, `Tools/Checks/wmi-queries.json`, lets the 15 that were there
  stand, each with why: they run inside a test machine or once at install, never on the host while
  runs wait, and one removed makes the guard say the number can drop. A file or a line that does not
  name a `Win32_` class is passed over before the rules look at it: judging every line of 771 files
  took 69 seconds under Windows PowerShell and 28 under PowerShell 7, and this takes 2, with the
  same 22 findings. In `check-powershell-51.ps1` the search for bytes beyond ASCII went from 24
  seconds to one, by a regular expression in place of a loop over 4 million bytes. The release runs
  it with the other guards, its `-SelfTest` runs on the build machine, and `AGENTS.md` counts six
  guards.

- ✅ **The developer version, 99.99.99.0, is held to one value wherever it is written.**
  Every build that is not a release carries it: the add-in through the two version attributes in
  `Properties/AssemblyInfo.cs`, the mail server and its tools through
  `McpServer/Directory.Build.props`. `Tools/Switch-AddInBuild.ps1` stamps it into a dev build's
  manifests, and `Testbed/host/Publish-AddInPayload.ps1` builds at it by default and refuses it for
  a release. The add-in's updater takes a major of 99 for a developer build and never updates one.
  Nothing tied the six places together; the code-sharing survey counted three of them (X04).
  Invariant 17 of `check-pinned-constants.ps1` fails when the six disagree, when their value is not
  four parts, or when its major is not the one the updater takes for a developer build: had the
  add-in's version moved alone, a developer build would have updated itself to the latest release in
  the Outlook that ran it. It was broken four ways on the workstation - one place drifting, the
  updater's major drifting, an attribute gone and a version cut to two parts - and failed each time.

- ✅ **A test run can put a debugger on Outlook and repeat its drafts until Outlook crashes.**
  Two Outlook crashes in `mso40uiwin32client.dll` on 2026-11-18, both while a draft was written,
  left no dump, though Windows Error Reporting's local dumps were armed, and the evidence says the
  dump was lost inside WER. A hunting run,
  `Testbed/host/Invoke-LiveTierOnGuest.ps1 -HuntFirstChance`, attaches
  `Testbed/guest/Watch-OutlookFirstChance.ps1`, Windows' own debugging API through `Add-Type`, to
  every Outlook of the suite's session. It writes one full dump at the first first-chance access
  violation in that module, before any handler runs, and one at any second-chance exception, and
  passes every exception back to Outlook; kill-on-exit is off, so Outlook outlives it. It is off by
  default, so no ordinary run has a debugger attached, and refused on the Exchange VM, with a filter
  or with a signature step. The dumps land beside the WER evidence, and the summary says how many
  rounds ran.
  `-HuntVariant` says what is repeated. Legs, the default, runs the tests the two crashes struck in,
  each in a dotnet test of its own, for up to 20 rounds or 60 minutes or until a dump, and
  LegsOtherFolder does so with the main window on the Calendar. Every other variant runs
  `T2/LiveHuntDerivedDraftTests`, which makes drafts in a loop for `-HuntLegMinutes` (10 by default)
  or until Outlook ends and writes one line per draft; nothing but the hunt's suite script starts
  that loop. ProductLoop makes the product's replies and forwards in the windowed Outlook,
  OtherFolder does so with the main window on the Calendar, and NoWindow in an Outlook that COM
  started with no window. NoFormPage follows the product's direct route without the "Message" form
  page, and BareCreators calls Reply() or Forward() and releases the result unsaved. PersonTyping
  types a line into an open compose window before each of the product's drafts, as a person writes
  while an agent drafts. ColdStarts ends Outlook and starts it with no window up to a hundred times
  a leg, with a reply and a forward in each. AgentLoop goes round the way an agent does:
  `reply_draft`, `update_draft` of that reply and `forward_draft`.
  Switches change one step. `-HuntShowEach` shows and closes a compose window before each draft,
  `-HuntTypeEach` types into it, and `-HuntReleaseAfterClose` lets go of its Word document only
  after the close. `-HuntDisplayEach` has the product show each draft, its default, and closes the
  window; `-HuntKeepReplyOpen` leaves the reply's window open through its update, and
  `-HuntOpenInOutlook` has `open_in_outlook` open that window. `-HuntPromoteAfter` re-opens each
  draft and activates its window, and `-HuntReadAfter` re-opens it and reads its editor without
  that, as the live tests read drafts. `-HuntSignature` signs the drafts with a test signature that
  is deleted after the leg, `-HuntSignatureWithoutPicture` makes it without its picture, and
  `-HuntUpdateBodyOnly` has the update change the body alone, as `update_draft`'s description tells
  an agent to. `-HuntAblate` leaves one step out of the Legs tests, and `-HuntTraceClr` traces the
  .NET runtime's exceptions. `-WithoutAddIn` turns OutlookAI's add-in off for the run and works
  outside a hunt too, since 2026-12-21; its old name `-HuntWithoutAddIn` still works.
  A hunt also records Office's build and the module's file, the .NET exceptions Outlook threw, which
  add-in Outlook runs and whether it is connected, the test host's threads by id, Outlook's compose
  windows by handle around each update, and every 100 drafts Outlook's memory, handles and open
  inspectors. After a crash it says where each item it had made is, by its EntryID, also in an
  Outlook started again. Its minutes run on a stopwatch, because a frozen guest's clock jumped 46
  days in the middle of a hunt. The hunt's own lines in its console file are in the ANSI code page
  and `dotnet test`'s in UTF-16 without a byte order mark; the runner reads both, so the summary
  says PROVEN when the sweep for test mail ran and left nothing, where it said NOT PROVEN for every
  hunt until 2026-12-16.
  What the hunts found is in the runbook's section 4.15. The crash needs neither OutlookAI's add-in
  nor the new mails and the layout read of the typed-text tests. In November a loop crashed when
  each of the product's drafts was re-opened and its window activated, on the 121st draft with
  nothing else done and no signature, and made 802 without a crash when none was. On 2026-12-15 a
  run of the suite, `20261215-145819-unindexed-942468461835`, crashed Outlook 5.7 s into the
  reply-signature test with nothing activated, as far as it recorded, so activating is not needed
  either. What crashed every time was a signature on the drafts together with the test's own read
  after each call: all ten such runs, on both kinds of guest, each in an `update_draft`, ten crashes
  in 794 calls, also without the signature's picture. Without a signature the same loop made 8,450
  calls with no crash. All ten dumps show Outlook releasing an inspector at a client's request; the
  six that can name the client name the product's own thread, as the update lets go of its
  inspector. What the test's read leaves behind for that is not known.
  What an agent does crashed nothing: 14,519 calls with a signature on the reply and the forward and
  nothing read, 4,267 of them with each draft shown and closed, and 8,859 with the reply's window
  left open through its update, which every update replaced with a new one. Nor did 2,431 drafts
  beside a person typing, nor 351 cold starts, 251 of them with signed drafts and the tested
  commit's add-in. After a crash the mailbox had lost the newest drafts for good, and an item still
  opened by its EntryID that no folder listed, which is why the live tests look up what they made by
  EntryID since. T1 `HuntPlanTests` and the self-tests of the runner and the debugger pin the
  variants, the switches and their refusals.

- ✅ **A live test drives the task pane on a test machine, with a stand-in for the Claude Code CLI.**
  Decided by the maintainer on 2026-11-18 (Q168 (b)): nothing tested the pane, so the code-sharing
  refactor's stage S4 could not show that it still worked. T2 `LivePaneTests` has the MCP server
  open a tagged draft with a test signature in a compose window, types an instruction into the pane
  and clicks "Edit current draft" with the Win32 messages typing and clicking send, and reads the
  open window back, read only. The pane's requests go to `ClaudeCliStandIn`, which the test compiles
  with the .NET Framework's own C# compiler to where the add-in runs Claude Code, answers the body
  and a signature name the test chose, and keeps every message, with the pictures and files in it
  byte for byte, for the test to read. It goes only
  onto a test machine - the live opt-in and a profile that is not Production come first - never over
  a real CLI, and is removed when the test ends, so the product needs no automation entry point. The
  test checks that the pane still writes one paragraph a line, that its AI's signature choice (Q162
  (b)) follows the body and replaces the agent's signature, that the chosen signature's picture is
  embedded (D47), and that "Select the best signature" then puts in the signature the stand-in names
  next. Since Q226 it also has the pane rewrite a draft the agent made with signature "none" and
  checks that the AI's choice is added, its picture embedded, and that nothing was asked of the
  stand-in before either click. Since Q248, on 2026-12-21, the AI's choice in the first draft is the
  account's default for new mail, which until then left the agent's signature in; and a third draft,
  which the agent made without naming a signature, gets the account's default with a link in it. The
  AI choosing that same one leaves it as it is, and "Select the best signature" then puts it in over
  itself, which the test measures without judging it: the signature's text, its pictures and the
  mail's paragraphs. The drafts are saved ones, which the opening choice that Q225 removed never
  touched, so that removal is held by T1 `TaskPaneSignatureChoiceTests`. Both drives passed on
  `OutlookAI-Unindexed` and `OutlookAI-Indexed` on 2026-12-15, with the add-in of `27ba2f8`. On
  `OutlookAI-Indexed3` on 2026-12-21, with the add-in of `f12e069`, all three drives passed, 23 of
  23: the AI's choice of the account's default replaced the agent's signature, the default with its
  link was left as it was, and put in over itself it kept its text, its one embedded picture and the
  mail's 7 paragraphs. `LiveOutlookTestMailer` gained the read of an open draft and the close that
  discards it, both refusing a draft without this run's tag. A test machine's checkpoint holds the
  add-in of the day it was made, so `Testbed/host/Invoke-LiveTierOnGuest.ps1 -WithAddIn` builds the
  tested commit's add-in with `Publish-AddInPayload.ps1`, installs it on the frozen guest before
  Outlook starts - elevated, then one start NOT elevated to `ADDIN-READY` - and marks the run for
  the test; a run without it gets a PROVED NOTHING line from the test, as a machine without a
  population does. On `OutlookAI-Unindexed` on 2026-11-18, with the add-in of `4d46b49`, the pane
  wrote the stand-in's four lines as 4 paragraphs, its AI replaced the agent's signature with the
  one the stand-in named, and that signature's picture was embedded, 0 of 1 left a link (runbook
  section 2.3). Beside it, the headless tests that count Outlook's windows found two more at their
  end than at their start in two of eleven runs, both on an indexed guest. Named, they were a
  tooltip and its shadow, there from the moment the pane test closed its compose window. A tooltip
  comes up at the pointer, which nobody moves on a test machine, so the pane test now moves the
  pointer to the screen's bottom-left corner before its compose window comes up and after it closes,
  and lists what it leaves on screen with the headless tests' own window listing. A second test,
  since 2026-12-28, is about requests that bring no answer. The stand-in says that it is thinking,
  starts a second process and falls silent: the pane counts the time, and Stop, and closing the
  draft, each leave neither process running and the draft as it was. It fails as Claude Code does,
  and the pane says why. The arguments the add-in in Outlook starts it with are read back one by
  one, and "Draft new email" asks before it replaces a draft that holds something, sends nothing of
  it, and starts at once on an empty mail with a signature. On `OutlookAI-Indexed` on 2026-12-28,
  with the add-in of `6b7ea5b`, both tests passed: no process was left 1.0 s after Stop and 1.1 s
  after the draft closed. T1 kills a .NET Framework host in the middle of a request, which stands
  for Outlook ending, and finds both processes gone. A third test holds each of the stand-in's
  answers back until it has typed a line in the open window (question 264): two answers that were
  overtaken stay out of the draft, the third, during which the mail was only saved, goes in, and the
  draft then holds it and both typed lines. Stop in the second call leaves the draft with the typed
  line, and "Draft new email" sends a line typed after the press and nothing of the draft it
  replaces. All three passed on `OutlookAI-Indexed` on 2026-12-28 with the add-in of `c66d9de`, and
  no process was left 1.0 s after that Stop. Where a test reads a signature the pane put in, it
  first waits for the pane's own word, "The AI chose the signature" or "Applied signature", which
  comes after the pictures are embedded: a run on 2026-11-20 read in between and found the picture
  still a link. Until 2026-12-29 the tests sent a button its own press, which misses what happens to
  a click of the mouse. Two of them now click with the mouse, on a test machine whose mail window is
  too low for the whole pane, and that is how three faults of the clicks were found, each named under
  Fixed or at the Stop button. The request test double-clicks "Edit current draft", which has to
  start one request and leave it running, goes to Stop and back with the keyboard, listens to the
  pane as a screen reader does, and clicks a button and the instruction box with another program in
  front. The test of "Edit selection only" clicks that button, and "Done!" has to be in view after
  it. A new one switches the add-in off and on with a mail window open, which has to get its pane.
  All three passed on `OutlookAI-Unindexed`: on 2026-12-30 the request test, with the add-in of
  `cc396bb6`, and the day before the other two, with those of `e36d56bc` and `76c88751`. The program
  that listens heard "Working... 0 s", "Stopping..." and "Stopped. Your draft stays as you have it.",
  and no other running time. No process was left 11.1 s after Stop: the pane now first asks Claude Code to break
  off its answer, and the silent stand-in lets the 10 seconds for that go by. In two whole runs on
  2026-12-31, one with each Office, the click with another program in front brought no question on
  "Draft new email". Outlook's main window had taken it: as Outlook became the active program it
  brought itself over the draft, once, before the button had the click. Nothing of OutlookAI asks for
  that at that moment. A run that clicked a draft after each of 60 tests saw it after the two that
  show an Outlook search and end it, and what in those two does it is not found (runbook section
  4.27). The test now writes down for that click which window got the mouse and the keyboard, what
  came to the front, what the pane says and whether a request was sent. Where the main window took
  it, it says so and clicks once more, and that click has to count.

- ✅ **A live run can set a signature policy before Outlook starts, and measure what Outlook inserts.**
  Outlook reads an administrator's signature policy, a default deployed in its general mail settings
  and an account's own defaults when it starts, and the live tests run without administrator rights,
  where a policy cannot be written. So the live runner takes `-SignatureSettings GroupPolicy` or
  `-SignatureSettings Preference` (Q200 (a) and Q201, decided by the maintainer 2026-11-18): after
  the clock guard and before Outlook starts, a new guest script, `Set-SignatureSettings.ps1`, run as
  administrator, writes Group Policy's NewSignature and ReplySignature, or the same two in Outlook's
  own MailSettings, makes the test signatures they name and gives the hub account its own defaults
  beside them, through the shipped manage_signature. The run is narrowed to one live test, which
  opens a new mail, a reply and a forward the way Outlook's own commands do, reads which signature
  Outlook put in and whether its Signature button is open, and holds OutlookAI to the same. Those
  compose windows are the kind that crashed Outlook on 2026-10-04, and the runner keeps full crash
  dumps. The checkpoint the guest is restored to afterwards removes the setting, so the step runs
  only from a frozen checkpoint, never on the Exchange test machine and never with a green
  checkpoint. The values are written as expandable strings unless `-SignatureValueKind String` asks
  for plain ones. The guest scripts that drive the MCP server share one stdio client now.
  A third scenario, `-SignatureSettings PreferenceNoOwnNew`, gives the hub account its own default
  for replies under the deployed setting, so a new mail shows what that setting does for an account
  with no new-mail default of its own, and a fourth, `NoSetting`, gives it both own defaults and makes
  no setting at all, as the control. With `-SignatureDialog` a run reads Outlook's own Signatures
  dialog before the suite instead, through `Measure-SignatureDialog.ps1`, which presses nothing but
  Cancel: whether its default boxes, its signature list and its buttons are open, which a second
  live test holds OutlookAI's refusals to. It runs apart from the insert test because opening the
  dialog under a setting rewrites the accounts' own defaults. The two probes that read Outlook's
  dialogs share one copy of that code, `OutlookDialogUia.ps1`.

- ✅ **Tests cover how OutlookAI starts Outlook, waits for it to settle and reports a stuck one.**
  T1 runs every branch of the start policy over every combination of its facts, the record's and the
  log's formats, the rule that no free text reaches the log, the add-in stamp rule, the start lock
  between threads and after a holder dies, every variant of the report, the agent's error and the
  start block of `outlook_health`, the in-flight rule for a cancelled request and the rebuild that
  only attaches. A stdio test proves a cancelled request's wedged COM host is still ended at its
  deadline. On the Outlook test machines a live test connects to the running Outlook and checks the
  record, the log and health, and the disconnect test's two cold starts print what the settle wait
  cost and must have settled on every condition. On the Exchange test machine, whose Outlook syncs
  real mailboxes as it starts, a cold start only has to have waited until Outlook was 20 seconds old.

- 📝 **The Outlook hang of 2026-11-15 is written up: its timeline, its cause and what was measured.**
  `Docs/research/outlook-start-hang-2026-11-15.md` keeps what the investigation item in `TODO.md`
  held, now that the item is gone: what happened minute by minute, the deadlock between OutlookAI's
  connection and the Teams Meeting add-in as far as it was established, what was ruled out, which of
  Q175 to Q182 answers which part of it, and what the settle wait costs on the test machines. It
  names no person, mailbox or machine; the full report stays outside the repository.

- 📝 **The README says what to do when Outlook does not open or an agent says it is not responding.**
  A troubleshooting entry explains the Outlook without a window that hangs, gives the Task Manager
  steps and what ending Outlook can cost, and asks for the start log in a report. The section on
  Outlook's lifetime says when a launch is handed to a hung Outlook and that the server waits about
  20 seconds after any Outlook start; the server's README and `McpServer/Docs/com-host.md` describe
  the settle wait, the start lock, the limit, the record, the log and the report.

- ✅ **Test runs start only while the PC has room for them, and a pause switch holds new ones back.**
  With every testbed machine running at once, the host's 32 logical processors were 82 to 100 %
  busy: the maintainer's own work slowed down, and every run took about twice as long. A run now has
  to fit within three limits, which `Testbed/host/TestbedLoad.ps1` decides under one claim, so that
  two runs never both fit on one reading. The first is the load (Q195 (e), decided on 2026-11-18):
  the processors were less than 70 % busy over the last 30 seconds. On 2026-12-28 a program with 18
  workers at below-normal priority kept the PC at 99 % for hours, and no test run started, though
  Windows takes a processor away from such work as soon as anything else wants one. The maintainer
  decided the same night (question 268) that work at low priority no longer counts. The limit is now
  on Windows' own counter `% Priority Time`, the time the processors ran threads at normal priority
  or above: 36 to 41 % that night, where the PC was 96 to 99 % busy in all. Every line a waiting run
  prints, and the status of `Set-TestbedPause.ps1`, give both figures. Of a virtual machine that
  works hard the counter shows a third to a half: for the rest Windows runs it at its lowest
  priority, where it gives way to every other program. A machine another run took in the last two
  minutes counts at its full size, so the runs that waited do not all start in the second the load
  dips. The second limit is the processors (237 (a)): the test machines in use hold at most half of
  the host's together, 16 of its 32 - two Outlook machines and a build machine, one and two, or
  three build machines and the Exchange machine. Hyper-V's own processor caps and weights are not
  enforced on this host, which runs its root scheduler: a 25 % cap changed nothing. From 2026-11-30
  to 2026-12-28 it was three eighths, 12. A release's three runs need exactly 16 together, so one of
  them always waited, and a measurement that night showed the room: beside test machines at work, on
  a PC 100 % busy, four busy threads of normal priority got 92 to 97 % of a processor each. Both
  numbers were decided on the maintainer's behalf. Since that day the processors also go to the runs
  in the order they queued, whatever machine each wants. Before, whichever run looked first took the
  4 processors a build machine gave back, an Outlook machine needs 6, and at 04:19 that night ten
  live runs waited while more build runs queued. An earlier run whose machines are all busy is
  passed over. One that waits for processors or memory is passed only by a run that takes nothing it
  will need: with that run at work too, it still fits as soon as the first of the machines at work
  is free. Without that rule two Outlook machines at work and a third one's run first in line held
  ten build runs back at 17:25 that day with 4 processors free, and now 12 - 6 + 4 + 6 is 16 and a
  build run goes. In use is a machine with a live lease, taken by hand or by a process that still
  runs, and a machine may always start while none is in use. The third is the memory (236 (d)): what
  the host has available must cover the new machine's realistic size and what the machines in use
  will still take as they grow to theirs, with 16 GB kept free. Realistic is what a machine holds
  once a run has it going: a build machine 6 GB, the Exchange machine 8 GB, an Outlook machine about
  6 GB of its dynamic memory, which held 3.9 to 5.0 GB in the runs measured on 2026-12-15. The sizes
  come from one narrow Hyper-V query at the start, about 16 ms where `Get-VM` took 3 s, and a run
  that waits asks Hyper-V nothing. Whether the process of a lease still lives is asked by its id,
  0.4 ms where `Get-Process` took 21 ms (238 (b)). `pwsh -File Testbed/host/Set-TestbedPause.ps1
  -On` holds every new run back until `-Off`, for when the maintainer needs the PC, for gaming for
  example, and runs already going finish. A run waits up to eight hours for its turn, and one that
  gives up says as its last line and as the first of its summary that it is not tested, gave up its
  place in the line, and that nothing is red. Until 2026-12-28 a run for a build machine gave up
  after two hours, and one did in the minute it had become the first in line. The build runner looks
  at the switch and the load on every turn of its queue, before it touches a build machine; the live
  runner before its build and on every turn of its wait for a guest; the clone maker before it takes
  its source. A waiting run holds no machine's lock or lease, keeps its place in the queue, sleeps
  until a file of the testbed changes or 30 seconds pass, says what it waits for and since when once
  a minute, and is listed by `Set-TestbedPause.ps1`.

- ✅ **An old test item is gone from the real mailbox on the Exchange test machine.**
  The maintainer confirmed it by its EntryID on 2026-11-18 (Q138): an item the live tests left in
  that mailbox's Sent Items in July, when they still ran on his own computer. It is the only write
  that mailbox ever gets. A live test, which no machine's filter selects and which runs only when
  named, finds the item by its EntryID and its exact subject, both required. The EntryID is pinned
  by its SHA-256, so the repository holds no identifier of the real mailbox, and the count tripwire
  censuses that mailbox around the run, failing any other change. Two runs on 2026-11-18 found two
  things. A folder table on a cached Exchange store gives a short-term id, so the first run matched
  nothing and changed nothing; the item's own long-term id is read now. The second run moved the
  item to Deleted Items, but the delete on the copy the move handed back did not purge it, so the
  tripwire failed that run on the one departure, as it should. On 2026-12-15, as he answered Q219
  (a), its new EntryID in Deleted Items was read and pinned, and the purge was rebuilt to open the
  item afresh from that folder, prove it by id, subject and folder, delete it and read back one item
  fewer and no row with its subject. A new live test tried it in the test account first: there the
  old sequence left its item in Deleted Items under the same id, and the new purge took its own at
  once. Then the one-off purged the leftover: gone, Deleted Items 7 to 6, no tagged item left in the
  bystander, every other folder unchanged. The test account's trial stays in every write run.

- ✅ **A live run records the guest's clock and time zone around every call it makes into the guest.**
  In two measurement runs on a frozen-clock test machine, the machine's clock moved at least 1 hour
  20 minutes and 1 hour 55 minutes ahead during the suite, and waits of 7,200 and 9,000 seconds ran
  out after 40 and 35 minutes of real time. What was measured two days later fits both: Windows sets
  such a clock to the real date about an hour after its boot (runbook section 4.5c). Each call into
  the guest now reads the guest's UTC time and time zone as its first and last step, and the runner
  sets the two readings beside its own clock in `guest-clock.log`. A call over which the two clocks
  ran more than 60 seconds apart, or the time zone changed, is a warning in `run.log`, `summary.txt`
  and `summary.json`; the run's verdict does not change.

- ✅ **A probe on the Exchange test machine measures how folder and store IDs behave there.**
  `Testbed/guest/Measure-FolderIdResolution.ps1` reads, changing nothing, what three of the
  folder-ID fixes of November 2026 rest on. Reading the top folder of the mailbox Exchange
  automapped online takes 2 to 3 ms, as it does for the cached stores. That entry and the test
  account's own cached store carry one StoreID and one provider UID. A folder ID opens in the cached
  entry whichever StoreID is passed beside it, and an ID no folder has opens there too, as an empty
  folder whose every property is missing. And the test account's newest index rows are holiday
  appointments, whose index time is their creation time and whose subjects come back up to five
  times, created tenths of a second apart. It prints no name, address, ID or subject: those are
  compared through short hashes (Docs/live-tier-on-the-vm.md section 4.9). It can also start Outlook
  itself with no window, as the MCP server does, and time each store's first top-folder read, and
  between two markers it hands the host, the machine's network adapter can be cut and connected
  again (Q216 (5), decided on the maintainer's behalf on 2026-11-30). On 2026-12-15 the online
  entry's first read took 2.2 ms, and 2.4 ms with the adapter cut before Outlook noticed; no read
  waited. Both were local, and that entry is the automapped twin of a cached mailbox, so a shared
  mailbox with no cached twin is still to be measured. The shared attach the test scripts use starts
  an Outlook only when a script asks for it with `-StartWithNoWindow`.

- ✅ **A test-machine probe measures how Windows and the installer remove trust in the leaked key.**
  `Testbed/host/Invoke-TrustRemovalProbe.ps1` runs `Testbed/guest/Measure-TrustRemoval.ps1` on an
  Outlook test machine under its lease, from its frozen checkpoint, and puts the checkpoint back
  afterwards. One scenario adds a throwaway certificate to the user's Root store and removes it with
  certutil started exactly as the installer starts it, and records every question Windows asks: its
  text, whether it is shown, its default answer, what Yes and No do, and whether Windows still trusts
  the certificate afterwards. It found that every removal asks, that certutil waits for the answer
  (still waiting after two minutes), and that deleting the certificate's registry key instead leaves
  Windows' list of confirmed roots naming it, so writing the key back makes it trusted again with no
  question. The other scenario runs the built installer and its uninstaller against planted trust
  entries and checks that exactly the leaked key's go. Both pass (Docs/live-tier-on-the-vm.md
  section 4.8).

- ✅ **The tests address folders and stores by ID, as an assistant does.**
  The mailbox tests on the test machines look IDs up (Q131-Q136) through `list_accounts`,
  `list_folders` and `find_folder`, and make their test folders with `create_folder`, which refuses
  any name without the test-folder prefix. New checks pin the ID format: every single mistyped
  character and every swap of two characters up to 30 places apart is refused, a name or path is
  refused with the `find_folder` call that would find it, and an ID round-trips to the folder's
  whole entry id. Others pin how a search finds its folder in the index with no Outlook call, the
  refusal of an Exchange folder while Outlook is not answering, `find_folder`'s ordering and cap,
  every `create_folder` outcome, and the refusal of every argument this release removed.

- 📝 **The measurements behind OutlookAI's hidden compose window are kept in Docs/research.**
  The 2026-07-31 probe behind the invisible compose surface and the lifetime pin, recovered from its
  session transcript, and the raw logs of the Q118 pin measurement of 2026-10-03 were each in one
  scratch folder until now. Identifiers are replaced, and the probe's scripts and sources are kept as
  text so nothing runs them. Read against the probe's own results, the D49 record overstates in four
  ways, now written down beside them: it gives no sample sizes (22 runs in all), three of its runs
  attached to an Outlook an earlier run had started instead of a fresh one, rows 3, 7, 8 and 9
  overstate survival, and its 53-79 ms to an editor leaves out the 314-611 ms Activate before it. A
  TODO note saying an Outlook that outlived its holder without a pin weakened the pin's case is
  corrected: a holder's death releases references, and the pin guards against a window closing.

- ✅ **Live tests measure what writing a draft does to windows, to the focus and to the text.**
  The Q149 measurement is a collection of T2 tests that runs on the test machines' Office LTSC 2024.
  Because it ends and restarts Outlook dozens of times, it runs only in a run that selects it alone
  and reports NOT RUN in any other. Every attempt is one line of JSON with its HRESULT, and the
  plan, its decision rules, every line and the results are in `Docs/research/q149-draft-text`. Its
  first question was how a draft's text can be written: whether closing the hidden compose window
  ends an Outlook that has no window when no lifetime pin holds it, whether Word's editor can be
  had, or an edit committed, without activating that window, and whether a draft written as HTML
  alone matches today's, opened in Outlook and received through the test machine's mail sink. The
  runs of 2026-11-17, on both kinds of machine, found that without the pin the close ended a
  window-less Outlook in 40 of 40 drafts. An inspector never activated refused its editor in every
  trial (86 of 86, waits of 30 seconds and of 180 included), and no Windows-level show of a window
  changed that, but after one activation in a process every later inspector handed it out (120
  of 120). An edit made that way reached the draft when committed with ModifiedFormPages and
  Close(olSave) (60 of 60 in a window-less Outlook, 40 of 40 in a windowed one), and not with
  CurrentItem.Save (0 of 100). What these runs did not see, and a run of 2026-12-28 did, is that
  such a draft leaves Outlook with a `winmail.dat`: they read the received copy in Outlook, which
  hides it. No draft written as HTML alone looked the same as today's, opened in Outlook or as
  received. As the maintainer decided on 2026-11-18, the suite stays (Q210 (a)) and has seven cells
  more, which run the product itself. P1 runs its drafts in an Outlook with no window, three starts
  of ten drafts each, recording each draft's route, every window shown and every change of
  foreground, then ends the session and watches Outlook end. P2 has two sessions draft in one such
  Outlook and checks that the first to leave keeps the hidden window and the last closes it; P3
  drafts in an Outlook a program started in which a window was then shown, where nothing may be
  activated. In these a small window of the test's own holds the foreground before each draft,
  standing in for the program a person types in, and each draft records how long the foreground was
  elsewhere and where it went. P4 and P5 repeat P1 and P3 while that window types a character no
  draft holds, 25 times a second, and count the keys that did not reach it and those found in the
  stored drafts. Q211 opens drafts in Outlook's own compose window, types into it through Word, and
  reads the style and spacing of the typed paragraphs beside the product's drafts of the same text
  (Q211 (b)). Every cold start is logged for Q180 (b): the time until Outlook answered, Windows'
  verdict on it every 100 ms, and any hang. Run on 2026-11-18, they found typed text in Word's
  "Normal" style with no space before or after, as in the product's drafts without a signature,
  while with a signature the product's text took the signature's "Normal (Web)", 5 pt before and
  after, until Q222 (a) gave it the Normal style; 22 cold starts answered in 2.3 to 4.1 s and none
  hung (stage 4). Since 2026-12-15 cells P6 to P9 put Windows' default foreground lock of 200 s in
  effect for themselves, where the test machines have one that never runs out, and wait out 215 s
  without input or a change of the foreground before a step, with controls that show the instruments
  see a real loss (Q223 (b), stage 5). Under that lock the one compose window per start took the
  foreground once in 12 promotions made after the lock had run out, and four trials arranged like
  that one did not repeat it.

- ✅ **Tests that can read the machine's time zone run again in Central European time.**
  The build machine runs the suite in UTC (Q126), where the machine's zone and UTC are one zone, so
  a test that compares a local time with a UTC one only proved them equal. After the suite, every
  run now switches the machine to W. Europe Standard Time, runs the tests marked `[Trait("TimeZone",
  "Machine")]` once more, and switches it back before the self-checks. The summary, its JSON and the
  exit code report both runs. A new check, `T1/TimeZoneMarkerTests`, fails any unmarked test whose
  code, or the code it calls in the product, reads the machine's zone, and names the call chain to
  the read. It found 323 of the 2,676 test methods, in 39 classes; 145 of them reach the zone only
  through a product conversion that reads it for a local time alone, which a reading of the code
  cannot tell apart. All 323 are marked; their 383 test cases took 1.2 s between them in a recent
  full run. As the maintainer decided (Q144), a marked test is rewritten to set its own zone when it
  is next changed, and then loses its mark.

- ✅ **The signature tests try the profile, folder and default settings on a test machine.**
  Three live tests set a value the user could set themselves, check what OutlookAI does with it,
  record what Outlook's own signature editor reports, and put the value back: Outlook running on a
  profile other than the one recorded as its default, a default deployed for every account in
  Outlook's settings, and a signature folder moved elsewhere. A snapshot of the registry, beside the
  snapshot of the signature files, now fails any signature test run that leaves a signature setting
  changed: the defaults in every profile, the folder, the policies, the roaming switches and the
  default profile. Their first run, on the unindexed test machine on 2026-11-17: with Outlook on
  `OutlookAI-Tier` and `CorpusProfile` recorded as the default, a draft got the running profile's
  default; a folder moved while Outlook ran was listed, written to and used by OutlookAI, and
  Outlook's own list of signatures showed what was in it. What Outlook makes of a default deployed
  for every account could not be read that way, written while Outlook ran: its signature settings
  reported no default with it or without it. The live runner's -SignatureSettings step measured it
  on 2026-11-18, with the setting made before Outlook starts. Since Q228 (b) the deployed-default
  test also checks that, with the value written, manage_signature refuses to create, change or
  delete a signature and to set a default for the scope the value leaves alone; it did on both test
  machines on 2026-12-15.

- ✅ **Live tests check folder IDs and find_folder on a real Exchange mailbox, writing nothing.**
  Folders and stores addressed by ID (Q131-Q136) reached a real Exchange mailbox through T1 and one
  measurement only. Three live tests that write nothing now run on that machine: every folder of the
  test account carries a 66-character folder ID of kind X that reads back to an Exchange entry id,
  find_folder finds the Inbox by its name under the ID list_folders gives, and a search scoped to
  that ID answers while an Exchange-shaped ID no folder has is refused. Their first run, on
  2026-11-18, confirmed the IDs and found two things for the folders-by-ID code to settle: the test
  account's storeId names both its cached store and the online entry Exchange automapped, so
  list_folders and find_folder show its folders twice, and an Exchange folder ID no folder has was
  answered, not refused. Both are settled: the mailbox is listed and resolved once, through its
  cached entry, and the ID no folder has is refused. A fourth test checks that every store of the
  profile has a 28-character store ID, the automapped entry's too. create_folder's refusals and the
  refusal while Outlook does not answer stay with T1: reaching them there would take a write or a
  stopped Outlook. The test-side MCP client on that machine passes find_folder and lets
  create_folder make a folder only in the test account, and the guarded session follows the new
  folder interface.

- ✅ **The Exchange test machine writes in a dedicated test account, and only there.**
  A Microsoft 365 account the maintainer gave for extensive testing joined the machine's Outlook
  profile beside the mailbox it already held, and is the hub its live tests may write in (Q137,
  settled 2026-10-11); that mailbox, real mail, is a read-only bystander the count tripwire watches.
  The write-safety design proposed on 2026-10-03 is built for that account:
  every address a test hands to Outlook, in-process or through the MCP server, must be the test
  account's own; every item a run makes carries the test tag and a run marker the host records before
  the run starts; a reply, a send, a move or a delete touches only the run's own tagged items in the
  test account; and the sweep takes back only items of a recorded run, by tag and marker, so an aborted
  run's leftovers go with the next run and never by a subject pattern. The sweep looks for the tests'
  own folders every time, also when no tagged mail is left, and a folder that will not open counts as
  not proven, where it counted as empty. After Outlook's copy it sweeps the mailbox as the server
  holds it, through a MAPI session of its own: on 2026-12-28 the server still held an empty test
  folder and one mail in the Outbox that Outlook's own copy did not show. The first run with that sweep
  removed both, on 2026-12-29. It deletes a mail only when its subject carries the tag and the marker
  of a recorded run, and a test folder only when it is empty, and a run that leaves something there
  fails. Exchange also maps the test
  mailbox into the profile a second time, as an online entry reached through the real mailbox's Full
  Access; before every baseline the tripwire now proves by the store's record key that the hub's name
  is the test account's own store and that the second entry is neither censused nor written through,
  or the run refuses. Neither address is in the repository: `Testbed/testbed.json` names each account
  by its role, a run reads the address from that account's gitignored credential file, and the same
  check refuses a run whose settings name an account the machine's Outlook has not signed in. Another
  test machine's settings are refused only for such a placeholder in their own section, never for the
  accounts the Exchange machine records, which had stopped every Outlook guest's live run. The
  live runner runs this machine with the broadest filter it can honestly run, carries
  its state from run to run, because a restored offline data file is older than the server, and sets
  the data files aside when a checkpoint is restored, has Windows Search rebuild its index, and waits
  until each indexed mailbox has one index root before the tests start. A tagged item that was
  already in a read-only
  mailbox before a run is reported and left alone instead of failing every run.

- ✅ **A script signs a second Microsoft 365 account in to the Exchange test machine's Outlook.**
  The sign-in script opens Outlook's own Add Account dialog in the running Outlook and types the
  address and the password through the machine's virtual keyboard, as for the first account; each
  account keeps its own encrypted credential file, picked by address, and a verification-code secret
  is optional. After the password the script reads the page Microsoft shows before it types
  anything: a page that asks for a code is answered when the account's secret is stored, and any
  other request for a second factor, or for one to be registered, stops it with a message for the
  maintainer, and nothing is clicked on his behalf. The test account signed in on 2026-10-08 without
  a second factor; its code secret has been stored since, so a code page would be answered. Since
  2026-11-17 the same script also signs the test account, and only it, in to Outlook on the web in
  an InPrivate Edge window on that machine, for the roaming-signature measurement the maintainer
  allowed (Q161 (c)), answers "Stay signed in?" with No, and signs it out again.

- ✅ **Three probes measure signatures, the offline window and index ids on the Exchange test machine.**
  `Measure-SignatureRoaming.ps1` reads the machine's Office build, licence and signature settings,
  opens Outlook's Signatures dialog and closes it with Cancel, and looks for the hidden folder
  roaming signatures live in: on 2026-11-17 Office LTSC 2024 16.0.17932.21000 showed the classic
  dialog with no sign of roaming, and a signature made the test account's default in Outlook on the
  web had no copy in Outlook an hour later or after a restart (Q147 R3). That was with the testbed's
  policies that switch Office's connected experiences off, and Office past its activation grace. On
  2026-11-18, with those four policy values removed and the grace re-armed (Q194 (b)), the same kind
  of signature arrived about three minutes after it was saved: a `<name> (<address>)` copy in the
  signature folder, set as the test account's default for new mail, still there after an hour and a
  restart. With the policies back and the grace kept, it did not come, and Outlook's Options no
  longer offered "Store my Outlook settings in the cloud" at all. So this Outlook roams signatures
  unless connected experiences are switched off, and Outlook's own copies show it, as OutlookAI's
  evidence rule expects. The probe also reads now whether "Store my Outlook settings in the cloud"
  is on: it was. The hidden folder could not be seen on the server even while either signature
  existed, so the probe's server-side reading proves nothing. `Measure-OfflineWindow.ps1` moves the
  test account's "Download email for the past" slider through its eleven positions and reads the
  profile after each: the months are property 0x6649 and the days 0x665A, always written as a pair,
  and LTSC 2024 offers 3 and 5 years; a pair written into the profile while Outlook runs, as the
  add-in would, is kept when Outlook quits and shown at its next start.
  `Measure-ExchangeIndexIds.ps1` found that a cached Exchange folder's id does not lead to its
  Windows Search row the way a PST folder's does: the row carries the offline file's own node id,
  which the id lacks and which changes when the file is rebuilt. Each probe has a self-test, and the
  slider probe changes nothing but the test account's own setting, on that machine, before its
  checkpoint is restored.

- ✅ **The OutlookAI add-in is installed on the Exchange test machine, and its tests run there.**
  Installed on 2026-11-17 at the maintainer's decision (Q140 (b)) through the testbed's own
  two-phase installer, it reached ADDIN-READY with 8 of its 13 Outlook settings applied; the other
  five, the Cached Mode ones, that build still wrote as policy, which takes an administrator. The
  machine's live-run filter stops leaving out the tests that read the add-in's registry state. The
  checkpoint made then is `CP-08-ADDIN-READY`, which the later ones build on.

- ✅ **A test run takes whichever copy of its test machine is free, so several run side by side.**
  Eight agents were queueing on one build machine and the two Outlook test machines, and the
  maintainer asked for as much parallel work as the host allows, extra machines included. The build
  machine has two copies, `OutlookAI-Build2` and `OutlookAI-Build3`, and each Outlook test machine
  one, `OutlookAI-Indexed3` and `OutlookAI-Unindexed3` since the move to .NET 11, each made in about
  two minutes from the checkpoint its source's runner restores, with the same computer name,
  account, mailboxes and frozen clock (`Testbed/host/New-TestbedClone.ps1`). The build runner takes
  whichever build machine has nobody on it and names it in its summary; the live runner takes a
  machine by name as before, or the first free one of a kind with `-Kind Indexed` or `-Kind
  Unindexed`. How many run at once depends on the room the PC has, in the entry on runs that wait
  for it. A resting copy holds disk and no memory, and the idle-saver watches every copy. The
  Exchange test machine is never copied: it holds a real Microsoft 365 sign-in.

- ✅ **A release or a build-machine run fails when it finds personal data in the repository.**
  An audit of 2026-11-17 found a third party's shared mailbox, a delegate's name, a colleague's
  first name and the maintainer's own user name, computer name and mailbox details in this public
  repository, most of them written there by agents. `Tools/Checks/check-personal-data.ps1` looks for
  them in every tracked file: the known values from a private list kept only in the maintainer's
  checkout - nothing about them is committed, not even a hash, which a dictionary would turn back
  into a short word (Q196) - and, by shape, an e-mail address outside the reserved domains, a
  profile path with a real-looking user name, a private key, a key or certificate file, a Windows
  default computer name, and the names of the machine it runs on. A finding names the file, the line
  and the rule, never the value. The release runs it under both PowerShells and refuses to pass
  without the private list. Its self-test runs on the build VM, which gets a copy of the list for
  each run: it goes straight from the checkout to the VM, is never fetched back, and is reverted
  with the VM, and a run that finds no list says so on its summary's first line. A run that has to
  stage packages first, and so runs the machine's half twice, gives it the list both times. A
  baseline in `Tools/Checks/personal-data.json` lets HEAD keep, per file, the occurrences it still
  has and not one more. `.gitignore` now also keeps out `*.p12`, `*.snk`, `*.pem` and `*.key` beside
  `*.pfx`, and the guard fails if those rules go (Q190).

- ✅ **Git hooks refuse a commit, a commit message or a push that would publish personal data.**
  `Tools/Install-GitHooks.ps1 -Execute` puts pre-commit, commit-msg and pre-push hooks into the main
  repository's `.git/hooks`, which every worktree shares, with a copy of the guard for them to run,
  so a worktree on an older branch is checked as well. They read the private list of real values in
  the maintainer's checkout, from any worktree. A commit fails only when it adds an
  occurrence to a file, so an edit next to a value HEAD still holds goes through. Tried in a scratch
  repository on 2026-11-17: a value in a file, in a commit message and in a pushed commit was
  refused, from the main checkout and from a linked worktree, and a clean commit and push went
  through (Q190).

- 📝 **AGENTS.md matches what was decided, and asks for a test machine built from nothing.**
  Nine places had fallen behind: where the live tests run, how many mailboxes the Exchange machine
  has, when Windows updates itself there, what the clean-up after a live run reads and what the count
  of mails notes without failing, which packages the build uses, that the git hooks run a copy of the
  check for personal data, and where the code that registers the mail server names Claude Code. New is
  the step before a release that changes the test machines or their documents: one machine is built
  from nothing by those documents, which showed on 2026-12-30 that Office's install files were missing.
  New as well is the rule behind that step: the data and the knowledge to build every test machine are
  in this repository, and what it cannot hold is named with where it comes from. The maintainer's
  decisions of 2026-12-31 (question 294).

- 📝 **AGENTS.md says to write placeholders, never personal data, in everything committed.**
  That covers every tracked file, commit message, TODO item and release note: `<user>`,
  `<computer>`, an address under a reserved domain, or "the Exchange VM's mailbox". The real values
  are kept only in the maintainer's checkout, in `.work/personal-data/identifiers.json`. AGENTS.md
  also holds the one-off exception for `git filter-repo`, the tool of the one history rewrite
  (Q187), and QUESTIONS.md records the maintainer's answers of 2026-11-17 on personal data in the
  public history, Q183 to Q193.

- ✅ **A live run brings back what Windows keeps of an Outlook crash, a dump and its own report.**
  The one-call runner switches Windows Error Reporting's own crash dumps on at every run, on the
  frozen checkpoints as they are, brings every dump back with the run's results, and reads each one
  with Windows' own debugging library: its summary names the fault, the code it struck in, the
  faulting thread's call stack and the classes of the objects that thread was handling. Nothing is
  installed on the machines and no checkpoint changed. A crash can leave no dump all the same: two
  on 2026-11-18, both in `mso40uiwin32client.dll` while a draft was written, left an Application
  Error event alone, though the arming checked out. The keys held what `Set-OutlookCrashDumps.ps1`
  writes, the folder takes a dump from Outlook's own account, and programs crashed by hand or
  reporting through `ReportFault` left a full dump with the same event, so those two lost theirs
  somewhere in Windows' own crash path. A run therefore also keeps each crash's event 1001, which
  names WER's report and where it filed it, in `guest\crash-events.log`, and copies that report's
  files from the machine's and each user's WER queue and archive into `wer\<guest>\`; the summary
  counts both. A third crash without a dump, on 2026-12-15, left that report (runbook section 4.15).
  The Exchange machine keeps its state from run to run, and so the dumps of earlier runs. On
  2026-12-28 two of them were counted as crashes of the next run, and 1.8 GB was copied and read
  again. What lies there when a run arms its dumps is now neither counted nor copied.

- 📦 **A release refuses a NuGet package with a known vulnerability, and an outdated .NET runtime.**
  It takes the place of the dependency review that ran on GitHub until 2026-10-03 (Q125), as step 7
  of `Tools/Publish-Release.ps1`, and it also runs on its own. `Tools/Test-VulnerablePackages.ps1`
  asks nuget.org about every package of the server's projects, direct or brought in by another, and
  a run that could not ask fails too. The first run found no known-vulnerable package in six
  projects. Since 2026-12-28 it also reads Microsoft's list of .NET releases, and refuses when a
  security release has come out after the runtime setup fetches for the mail server: Windows Update
  does not touch that copy, so such a fix reaches nobody before OutlookAI's next release. From 2026-10-04 a release also ran CodeQL's C# security queries, as an exception to the
  Dependencies rule, and from Q146 (2026-10-11) they counted every argument an agent passes to an
  MCP tool as untrusted. Their last run, on 2026-11-17, found six results. One was real: the install
  path of an elevated helper that no release ever carried, which went with that helper (Q145). Five
  were judged safe: the search index's SQL, which the search and thread tools reach only through
  `WsSqlBuilder`'s allow-list and doubled quotes, and four reads of registry values only the user or
  an administrator can set. CodeQL's licence covers only open-source code, so it left the release
  when OutlookAI moved to its Functional Source License (Q173 (b), 2026-11-18), and every build now
  holds the calls it watched to vetted wrappers instead.

- ✅ **Every build runs the .NET SDK's security analysers, and any finding fails the build.**
  GitHub's CI went on 2026-10-03, and the CodeQL scan with it; the maintainer chose the analysers
  that ship with the .NET SDK in its place (Q125). Every rule in their Security category that .NET
  11 ships runs as an error: in the MCP server's projects through `McpServer/Directory.Build.props`,
  and in the add-in through `NetSecurityAnalyzers.targets`, which imports the SDK's own analyser
  files into its old-style project. Switched on, they found 78 places in the server and one in the
  add-in. The DLL search (CA5392) is fixed, under Security. The rest were judged safe and are
  suppressed where they stand, each with its reason: the search index's SQL (CA2100), MD5 and a
  fixed-seed random in two tests (CA5351, CA5394), and the updater's TLS 1.2 (CA5386), where the
  analysers' own fix was measured to stop update checks reaching GitHub.

- ✅ **One command runs the live tests on a test machine and always leaves the machine at rest.**
  `Testbed/host/Invoke-LiveTierOnGuest.ps1` builds the chosen commit, waits its turn for the
  machine, prepares it, runs the tests the safe way, reads the suite's own safety checks as part of
  the verdict, and always puts the machine back to rest and saves it - so a test run no longer
  depends on someone repeating dozens of manual steps correctly. It serves the two Outlook test
  machines and their copies, and the Exchange test machine.
  In the night of 2026-12-28, with the PC's processors all busy, one question or one connection that
  failed could still cost a run, or every run behind it. Hyper-V did not answer whether the two machines
  a run could use exist; the runner kept that as "there is no such machine", never started, and held up
  the queue until it was ended by hand. A question that fails is now asked twice more over a new
  connection, and again on the run's next turn, and only an answer is kept: "there is no such machine"
  counts only when Hyper-V's list holds this PC itself, which every true list does. A run whose machines
  are all refused ends at once with exit 4, and a waiting run says why again every ten minutes. Two other
  runs were lost half an hour in, because a connection to their machine did not open ("State Broken"),
  one of them with its tests done; why it did not open is in none of the logs. Results are now fetched
  again over a new connection for as long as the run's lease lasts, half an hour. Every script of the
  test host opens its connections in one place, `Testbed/host/TestbedPool.ps1`, which tries again for
  three minutes. Only the opening is repeated, never a command, because one that was sent may have run. A
  machine that is not running ends it at once, and so does a password refused three times, since every
  refusal counts towards locking the account. The runner of the build machines, the restart of a guest,
  the frozen-clock check and the trust probe do the same, and the script that makes a new test machine
  stops when it cannot learn whether the name is taken.
  On 2026-12-29 a test hung, and its machine stood half an hour longer than the run's limit of two hours:
  the test host went on, and its open log failed the fetch of every result, 41 times. At the limit the
  runner now takes a picture of the screen, ends the test host and the OutlookAI helpers - never Outlook -
  and fetches what the tests that ended wrote; the summary names the test that hung. A file that is still
  in use is fetched as it stands, or left out, and the run's log says which. Nothing that ships to users is
  affected.

- ✅ **It is measured which date the search index gives appointments, contacts and tasks.**
  In a data file (Q98), appointments and tasks get a received date - their creation time - so they
  sort and filter like mail, and contacts get none. The test machines' measurement-mailbox tool can
  now hold each probe item until the index has it and record every column a search sorts by, and the
  script that adds a data file to a test machine can create an older-format (ANSI) one. Nothing that
  ships to users is affected.

- ✅ **The non-mailbox tests and every self-check run on a test machine, off the maintainer's computer.**
  It is a small virtual machine with no Office, no mailbox and no network, driven by one script. The
  script tests a named commit or branch - an agent's unfinished work included, once committed - on a
  machine put back to the same saved state before and after every run, so no run can inherit
  anything from the one before; callers queue for a machine, of which there are three since
  2026-11-17, each gets back a summary, the full test results and every log, and a caller stopped
  part-way leaves nothing running: a watcher it starts puts the machine back and saves it. Its runs
  reproduced the main branch's passing tests exactly - 3,005, and 3,346 at a later commit - in about
  four minutes each. Building it also found two faults in the step that finishes a test machine's
  Windows install - it checked its own work a moment too early, saw the install discs still attached
  and the first checkpoint not yet there, and stopped - and one in the step that creates a machine,
  which recorded a fixed memory size for machines that in fact had memory growing on demand up to a
  terabyte; all three are fixed. Nothing that ships to users is affected.

- ✅ **Every mailbox check that changes nothing is labelled, and the build proves it.**
  Fifty-four of the checks that run against a real Outlook now carry a "writes nothing" label (Q74);
  the build reads their compiled code - including everything that runs before and after them - and
  fails if any of them could create, change, move, send or delete anything, or reach a part of the
  product nobody has shown to be read-only. The Exchange test machine runs only the labelled ones
  while its Office can make no items, selected by a filter computed from the labels and not typed by
  hand. A short list of manual checks before a release, `Docs/release-manual-checks.md`, covers the
  Exchange-only writes no automated check can reach. Nothing that ships to users is affected.

- ✅ **On-behalf sends and shared or delegate Exchange drafts get checks that need no mailbox.**
  The drafts include replies. No check that runs against a real Outlook can reach these any more
  (Q74): none runs on the maintainer's own computer, and the Exchange test machine has no shared
  mailbox and may write in one account only. So the decisions behind them (which account a mail goes
  out from, which on-behalf name it carries, when a send is refused) now have checks that need no
  mailbox at all. How the product behaves is unchanged.

- ✅ **The test-mailbox tool lists a test machine's mailbox folders, read-only.**
  So what a build or a clean-up left behind - folders Outlook was asked to create, emptied folders
  moved to Deleted Items - can be checked with the project's own guarded tool instead of an
  improvised script.

- ✅ **The two Outlook test machines are built from scripts, each step proven and saved.**
  One machine holds its mail in Windows Search and the other is kept out of it, so that a search
  that answers and one that has to refuse are both tested. Each step ends in a saved state that a
  later step can start again from. Outlook's "a program is trying to access email address
  information" prompt is answered by a documented Outlook security policy, on the test machines
  only: they have no network, so their antivirus is permanently out of date, and Outlook then stops
  every outside program that reads an address, a message body or a recipient on an Allow/Deny prompt
  that nobody is there to click. The check of that step does what the tests do, it reads an
  account's address, and fails if the prompt appears; with the policy absent it caught the prompt
  within a second. The three Outlook settings that keep the classic, scriptable Outlook in place,
  once lost to a script run by hand, are set and stay put across restarts. The rebuild instructions
  restart a machine by the route that closes Outlook first, because a plain `shutdown /r`
  force-closes it exactly as killing it would. The local mail server is installed and starts with
  the machine. Outlook does not log in to it without a stored password: it asks for one before it
  ever connects, so mail would never have been collected. The account setup therefore stores one,
  any value, since the server compares it with nothing, and the server's own log shows Outlook
  logging in with it. The add-in is installed from the same commit as the tests, trusted without a
  prompt, and confirmed running inside Outlook. A second mail account, the one the tests use to
  check that a draft is written from the right account, files into its own mailbox and has its own
  default signature, set by the signature tool on the account itself and read back from there. The
  machine builds and runs the test suite by itself, from staged media with no network, with a
  settings file made from the mailbox names read off it. On the machine with a search index Outlook
  has to run without administrator rights for its mail to be searchable, so every check that talks
  to it runs without them as well, and the index was checked unchanged after every step that started
  Outlook. What the first builds got wrong is repaired, each in an entry of its own: test mail filed
  in a hidden folder, a default signature set on a mail file that only carried the account's address
  as its name, and a census that made folders in the mailboxes it was meant to count. Both machines
  have run the whole live suite since 2026-10-03.

- ✅ **The test machines get a local mail server, so the thirteen tests that send mail run as written.**
  The product's own send tool is among those tests. The test machines have no network, so the server
  runs on each machine itself: it accepts what Outlook sends and hands it straight back when Outlook
  collects its mail. It is Inbucket 3.1.1, a small free open-source program under the MIT licence,
  used as it comes, at the maintainer's request and as a deliberate exception to the project's rule
  against external applications (Q71). It was chosen over the two usual alternatives because it
  keeps each test account's mail separate, where the others would let two accounts take each other's
  mail at random, and because it takes any password, where the others refuse an empty one. It is
  never downloaded on a test machine: a script fetches the pinned release on the maintainer's
  computer and accepts it only when its fingerprint matches both the one its makers publish and the
  one recorded in this project, and the installer on the test machine refuses any copy that does not
  match. The installer starts the server whenever the machine starts, and then proves it works by
  sending test messages through it and reading them back - lines that start with a full stop, an
  attachment, deletion, a restart, and one mailbox unable to see another's mail - instead of only
  checking that something is listening. The test suite refuses to start when the mail server's ports
  answer in the wrong language, which would otherwise show up minutes later as mail that never
  arrived. Both Outlook test machines have had the server since 2026-09-24. Outlook turned out to
  ask for a password before it connects, although the server needs none, so the setup of the
  accounts stores one.

- ✅ **The test machines can be given the OutlookAI add-in, as a scripted step of building them.**
  The mailbox tests that check what the add-in sets up in Outlook can run there instead of failing.
  Two of those tests read settings only the add-in writes when it starts, and one of the two runs on
  both machines. A script on the maintainer's computer, `Testbed/host/Publish-AddInPayload.ps1`,
  builds the add-in from a named, committed version of the project - the same version the test suite
  on the machine is built from, so the tests check the add-in they are meant to check, not whatever
  was last released - and wraps it in the product's own installer. A script on the test machine,
  `Testbed/guest/Install-OutlookAIAddIn.ps1`, does the rest in two steps (Q100). The first has
  administrator rights: it installs the add-in silently, trusts it without the security prompt that
  would otherwise freeze an unattended machine, never starts Outlook, and always reports that the
  add-in has not run yet. The second has none: it starts Outlook once, checks that it really started
  without administrator rights, then checks the exact settings the tests read, down to their type,
  and that the add-in wrote them during that start and answers when called. Only this step can
  report the add-in ready. Beside the settings it watches the add-in's second start-up marker,
  `Mcp\LastReconcileUtc`, which is written at every start once the reconcile of the AI apps is done,
  failed or not, so a start that stopped part-way is told apart from one that never came. One step
  did it all at first, and the Outlook it started inherited the installer's rights; an Outlook
  started that way never adds mail to Windows Search, so on the test machine whose mail must stay
  searchable it broke the rule that Outlook only ever starts as an ordinary user. That one-step
  command is refused now. Both steps ran on a test machine on 2026-10-03, and the live runner
  installs a tested commit's add-in by them when asked to. **Building the add-in turned out to
  register it on the machine doing the building**, quietly pointing that machine's own Outlook at
  the fresh build; on the maintainer's computer that is the Outlook he works in. The build script
  stops that three separate ways and compares the machine before and after, and three builds left it
  exactly as it was - the first also caught, and removed, a certificate the signing step had left
  behind in a place nobody expected. The add-in writes nothing that affects which mailboxes are
  searchable or what is in them, so the machine kept deliberately out of the search index stays that
  way.

- ✅ **The test machines' small mailboxes get real, reproducible contents, so 36 more checks can run there.**
  Those 36 could never run on a test machine, because the mailboxes they read were empty, or held no
  attachments, senders or conversations; and 4 that ran but proved little should now prove what they
  claim. The project's measurement-mailbox builder can now also build three small, fixed sets of
  made-up mail: 56 messages for the mailbox the tests write to, 300 for the mailbox no test may ever
  touch, and 8 for the second account's mailbox. On the machine with a search index the first two
  also hold calendar entries, contacts and tasks, for the checks on items with no received date, in
  an entry of its own. Unlike the large measurement mailbox they carry what the checks actually
  read - senders and recipients, attachments of the kinds search used to drop (pictures, calendar
  invites, forwarded messages) as well as plain documents, conversations with several replies, read
  and unread mail, folders inside folders, and a folder of notices whose search word appears only in
  the subject. Each set is rebuilt identically from a recorded number, is tagged like the
  measurement mailbox so no test clean-up can ever select it, and is removed by the same two-key
  teardown. Before building, the builder proves on one throwaway message that every kind of write it
  needs actually lands, and refuses otherwise; after building, it reads every message back and fails
  if anything differs from the plan. The settings file's single list of mailboxes, which meant both
  "watch these for lost mail" and "measure search on these", is split into two lists, because the
  second account's mailbox has to be watched but holds too little to measure search on; a settings
  file written before the split behaves exactly as it did, and search checks on a machine with
  nothing indexed now refuse instead of passing having looked at nothing. The indexed test machine's
  measurement mailbox must now be built at the size of a real mailbox, 160,000 messages, before its
  settings will be produced, so the search speed limits are real tests there rather than
  formalities. The build also fails if the example settings file ever contains an email address that
  could belong to someone, as this repository is public. All three sets were built on both machines
  on 2026-10-03, and every item read back as planned. What the first trials there got wrong is
  repaired, in an entry of its own.

- ✅ **A script produces each test machine's suite settings file, no longer written by hand.**
  That removes the last manual step between the test machines and the suite's first-ever run on one
  of them. That file names every mailbox on the machine and says which one the tests may write to
  and which they must never touch; without it the suite refuses to start, and because it names real
  mailboxes it can never be committed as it stands. So the project now keeps a template of it that
  holds nothing but placeholders, beside a per-machine list of each test machine's own mailbox
  names, and a new script puts the two together for one named machine: it refuses outright while any
  value is still unknown, naming every one; checks the result against the same rules the suite
  applies before it touches a mailbox, plus the documented ones the suite does not check itself;
  writes it to scratch space; and prints the exact command that copies it onto that machine. **It
  will not write anywhere the maintainer's own hand-written settings file lives, however the path is
  spelled** - relative paths, forward slashes, junctions and short names included - and that was
  proved against the real file, which was left byte-for-byte unchanged. The template cannot quietly
  drift either: the build now fails if its fields stop matching the documented example's, and a new
  check feeds it, filled with made-up values, through the suite's own settings loader, alongside
  deliberately broken versions the loader must reject. The test machines' mailbox names were read
  off each machine and stand in `Testbed/testbed.json`, and every Outlook test machine's file is
  made this way. One documented rule turned out to be enforced less strictly by the suite than the
  documentation says: a mailbox declared untouchable but left off the list of mailboxes to watch is
  watched anyway, not refused. The maintainer had the documents corrected (Q77), and the script
  still applies the stricter reading.

- ✅ **The mailbox test suite can be run on a test machine, which it never could before.**
  The test machines are built from scripts and are deliberately bare: no development tools, no copy
  of the project, and no network connection. The suite needs all three, which is why twenty-odd
  checks that need a real mailbox had been waiting. Two scripts bring them. One,
  `Testbed/host/Publish-LiveTierPayload.ps1`, runs on the developer's machine and packs up
  everything the test machine cannot fetch for itself: the project's source, taken from a named
  point in its history and not from whatever is lying around, and every third-party component the
  build needs, in a folder the test machine can build from offline. It then rehearses the build's
  restore against that folder before shipping it, so a missing component is found in seconds on the
  fast machine instead of after a slow copy onto the slow one. The other,
  `Testbed/guest/Install-DotnetSdk.ps1`, installs the development tools from a copy staged
  beforehand, checks that the installer is the exact file expected, and proves the result by
  building and running part of the suite there. It reports one of four outcomes, and only one of
  them counts as ready. The first run found all 2,698 checks and executed a sample of them with no
  network at all. It also called a working machine broken, because it read the installer's result
  code as blank and not as success, while the tool it had just installed reported its own version
  two lines further down; it now tells 'this failed' from 'I could not tell'. The settings file that
  names a machine's mailboxes comes from a script too, in an entry of its own. Nothing that ships to
  users is affected.

- ✅ **A test-machine script takes a machine's mailbox out of Windows Search.**
  That is the only thing that makes the second test machine different from the first. The test setup
  is two machines, one whose mail is indexed and one whose is not, and half the mailbox checks
  depend on that difference being real; but both are built from the same file, so nothing had yet
  made the second one different and both halves would have been measuring the same machine without
  anyone noticing. The obvious shortcut - switching the whole Windows search service off - turns out
  to be the wrong answer and the script refuses it: that produces a machine with no search at all
  rather than a mailbox search has not been told about, which the product handles down a completely
  different and untested path, and it removes the very report the setup notes say to read to check
  the machine was built right. One existing check would simply have failed on such a machine. So the
  script takes the mailbox out of what Windows Search looks at and leaves the indexer running, and
  then proves the result by asking the index itself - twice, minutes apart, so "not indexed" can be
  told apart from "not indexed yet" - instead of reading back the settings it wrote. It gives four
  answers, two of which say in plain words that no answer has been reached yet, because a machine
  believed unindexed while it is quietly still indexing produces measurements that look fine and
  mean nothing. It has run on both machines since, and what those runs changed in it stands in the
  entry on the indexed machine's mail in Windows Search. Nothing that ships to users is affected.

- ✅ **A test machine's Outlook profiles, mail accounts and data files are built by scripts alone.**
  That part of rebuilding a machine was done by hand, once at considerable cost by driving the
  screen with a vision model. Now a settings file that Outlook reads once, when it starts, makes the
  profile with the mail account, and Outlook makes that account's data file itself, which is what
  ties the two together. A data file added to a profile that already exists is attached first and
  gets its exact name afterwards, by renaming it. The default profile is set the plain documented
  way, and the script refuses to name a profile that does not exist: that write would succeed, and a
  default pointing at a profile nobody created surfaces much later looking like an entirely
  different fault. The second mail account is built by a script with a data file of its own; one
  step writes a setting Microsoft does not document, and the script and the notes say exactly which.
  Running them settled what no source could. The profile with the mail account has to be created at
  Outlook's very first start, or its account stays unusable until Outlook is started again. A
  profile with no mail account, built from a settings file, stops on Outlook's "set up your email"
  window at every start, so the script refuses to build one unless someone will be at the screen,
  and points at the route that needs no one: Outlook's own no-email mode, followed by the data-file
  script. Outlook clears its import setting within five seconds of acting on it. A leftover one is
  cleared all the same, but only once the import has really happened, because it would rebuild the
  profile at a later start and cut the measurement mailbox out of it, and the measurement-mailbox
  builder refuses to start while one is set. The scripts were first written on Windows' own mail
  component, which refused them on these machines' Office: they had asked it for an interface under
  the wrong identifier, and asking under the right one works. The several hundred lines for it are
  deleted all the same, because the routes above are measured and simpler. Every script checks its
  own decisions on any machine without touching Outlook, and refuses to do its work on a machine
  that is not a test machine. Each ran from the same saved starting point, restored fresh before
  every one, and a full run from there confirmed all 20,000 items of that machine's measurement
  mailbox present, each exactly once and in the folder it belongs in. Two scripts stay an experiment
  that nobody needs so far: they would drive Outlook's account wizard the way a screen reader does.
  Nothing that ships to users is affected.

- ✅ **The test machines get an Office configuration of their own, narrower than the workstation's.**
  It installs Outlook and the rest of Office, without Visio, Project or the proofing tools a test
  guest never uses. It carries a licence key, so it stays in the scratch directory and never reaches
  the repository; what it contains is written down in the rebuild notes so it can be reconstructed
  from the key alone.

- ✅ **The test machines have a second mail account, for the checks on which account a draft is from.**
  Two checks create a draft from an account that is not the test mailbox's own and look whether it
  is written in that account's own mailbox; on a machine with one account they had nothing to look
  at. Both Outlook test machines are built with a second one now: a real account and not a bare data
  file, named after its own address, delivering into its own data file, with a signature configured,
  and deliberately left off the list of accounts nothing may write to. The two checks carry a label
  that says they need it, which is for selecting them where the account exists. The rebuild notes
  warn against using it to leave them out where it does not: run there, the checks say in the log
  that nothing about that path was verified, and that line is the one place the gap is written down.

### Changed

- ⚡ **A chat opened right after an update has its mail tools at once.**
  The first start of the mail server after an update took 6 to 12 seconds on a test machine, and 16 to
  33 with every processor busy: Windows' virus scanner reads each new file while the server waits for
  it. Claude Code waits 30 seconds for a server, and a chat whose server comes later has no mail tools
  until you open another one. Setup now starts the server once itself, while it registers it in the AI
  apps. That start answers nobody, opens neither Outlook nor your mail, and ends by itself. The first
  chat then had its server within 2 seconds, busy or not. Setup can take up to 15 seconds longer for
  it, and its log says how long the start took. If it fails, setup goes on. The silent update does the
  same.

- ⚡ **The mail server starts quicker, above all the first time after a restart of Windows.**
  .NET gives a server settings files, watchers and a line to Windows' event log that OutlookAI never
  used, and each is a file more to read at the start. Without them the first start after a restart of
  Windows took 9 to 14 seconds on a test machine with every processor busy, where it took 19 to 26,
  and any later start half a second. On a PC that is busier still it can take longer than the 30
  seconds Claude Code waits. Errors of the server go where they went, to the AI app that started it,
  but no longer to Windows' event log as well. Compiling the server ahead was tried too and left out:
  it saved no processor time.

- 🔧 **The Settings button has a gear, and OutlookAI Settings has an icon of its own.**
  The Settings button on Outlook's Home tab showed the picture of the AI Assistant button. It now
  shows a window with a gear, `ComAddInsDialog` from Office's own set. The window had the icon that
  Windows Forms gives a window without one. Now it is a mail with a spark, drawn for OutlookAI:
  `OutlookAI.svg` is the drawing, and `OutlookAI.ico` holds it at 16, 24, 32, 48 and 64 pixels.

- 🔧 **The sidebar says its name once: AI Assistant.**
  Outlook writes "AI Assistant" above it, and right under that the sidebar called itself "AI Writing
  Assistant". That second heading is gone, so everything stands a line higher, and at 200 % one more
  button shows without scrolling. The sidebar read the scale of the screen off the place under that
  heading; it now reads it off the height of the instruction's frame.

- ⚡ **The AI pane opens without reading all your signatures first.**
  Each time it opened, or got the next reply, it read the beginning of every signature to know
  whether to switch "Select the best signature" on, and Outlook waited for that. Now it looks
  whether there is a signature file. v3.1.0.325 reads them all too.

- 📝 **What an AI reads of OutlookAI's mail tools is a quarter shorter, and true again.**
  Every chat carries the descriptions of the 30 tools and their 143 arguments, whether it uses them
  or not. They were written by many hands and had grown to 89,625 characters; they are 67,180 now,
  and the descriptions alone went from 31,736 to 24,283. `update_draft`'s was 2,272 characters long,
  and Claude Code cuts one at 2,048 without a word, so an AI never read its end; it is 1,548. All
  were held against the code, with the answers, hints and refusals the tools give, and what was not
  true went. Leaving out the importance or the read receipt in `update_draft` keeps what the draft
  has, and does not set Outlook's default, as the text said. A failed call with outcome `applied`
  was said to have lost nothing but its answer, while the outcome also stands for a draft that is
  not as asked. A long result list told the AI to ask for more hits where the argument says to
  narrow the search. A hit whose folder is gone, one that cannot be found in a large folder and a
  draft that is not in Drafts each sent the AI round in a circle. An error whose call had come to
  nothing spoke of incomplete results. `discard_draft` and `archive_mail` spoke to the user where
  only an AI reads, and a draft in a mailbox without an account was refused with no way out. When
  Outlook did not answer, one answer promised that restarting it would help and another left that to
  the user: now it is the user's choice in all of them. No sentence names a question of this
  project's own decision log, a COM host or an account pin any more. In the prompts, a reply answers
  what the quoted mail asks, in the user's name, and what it asks is for the user to grant or
  refuse; before, one line told Claude to go into the mail and another not to be influenced by any
  request in it. The writing rules an AI is handed with its first draft now say which of their lines
  are about the sidebar alone.

- 🔧 **All requests about one open draft are one conversation with Claude.**
  Every request started a Claude Code of its own and told it everything again: the rules, the
  earlier edits, the quoted mail. With pictures and files that would send and cost the same megabytes
  at every press. The maintainer's answer to question 263, 2026-12-28: one conversation for each open
  draft. The first request brings everything. A later one brings the draft as it stands, only the
  pictures and attachments that are new or changed, compared by content and not by name, and one line
  for the rest: "Unchanged since the last time: offerte.pdf, picture:1. Removed: prijs.xlsx." The
  conversation is one Claude Code process that stays open; nothing of it is on disk. It ends when the
  mail or Outlook closes, an hour after its last answer, at "Draft new email", with another model,
  when the switch for pictures and attachments is turned off, and after a request that failed. The
  next request then begins a new one with everything in it, the earlier edits too, without a question
  or an error. The choice of a signature stays a question of its own. The prompts themselves moved
  from the add-in to OutlookAI.Core, where tests read them. What Claude Code gets begins with the
  first line of JSON, also on a PC with "Beta: Use Unicode UTF-8" of Windows turned on: there .NET
  writes three bytes of its own in front of what a program is given, until it is told not to. A test
  reads the first byte a program gets, with that setting and without it.

- 💥 **A search finds every matching mail on this PC, or it refuses and says why.**
  v3.1.0.325 gave its hits also when the Windows index did not have every mail, with a warning
  beside them in some cases and without a word in others. A search now compares, for every folder it
  covers, the number of mails Outlook has with the number in the index, together with the new mail
  it reads from Outlook itself, and it looks at the index's numbers once more after the search. Only
  when all of them come out does it answer. Otherwise it gives no hits: it says which mailbox and
  folder are not complete, how many mails are missing, what is wrong and what helps, with the repair
  ready for `fix_search`, which starts nothing without your yes. What comes by itself a search waits
  for inside the call, and so does `fix_search`: up to 40 seconds for a change that Windows Search
  has not taken in yet, and up to 130 for a mail it passed over. A folder of more than 10,000 mails
  whose numbers do not tell whether one is missing is compared mail by mail, and the search waits
  until that is done: 9 to 38 seconds for 88,037 mails on a test machine. The index's list of the
  folder is read once for that, and the index is asked again only about the mails that are still
  open. While the list was read twice, the middle one of eight looks took 19 seconds. Now the middle
  one of nine takes 13.
  Other calls can use Outlook meanwhile. What takes Windows Search longer, such
  as a mailbox it is still taking in, is refused, with how many mails are still to come. Windows
  Search passes over a mail when its own reader crashes or hangs on it. Asked for such mails once
  more it read all 22, 21 of them within 4 seconds and one after 64, so a search asks for them
  first. Only a mail that stays unread after that is called unreadable and offered for a move. While
  Windows Search has other work, up to 50 mails are asked for in the same way, and one that is still
  missing after 20 minutes is called unreadable then, so that one such mail does not keep a PC that
  is busy all day from getting an answer. That was not measured on such a PC. It holds for up to
  11,500 mails that wait, which is what Windows Search took in within that time on a test machine at
  its slowest. With more, an index is being built, and no mail is called unreadable. A search
  refuses when Windows Search is off, paused or stuck, when Outlook does not answer or does not give
  its new mail, for a mail Windows Search cannot read, for an account of which only the last months
  are on this PC, for a mailbox that Windows Search was told to leave out, and for a mailbox the
  index does not hold, where v3.1.0.325 said "not found in the local index" and listed the mailboxes
  it did know. A mailbox that was left out and is taken in again did not come back on a test
  machine: not by itself, not after a restart of Outlook, and not when Windows Search was asked for
  all its mail. The search then says that most of the mailbox is missing from the index, and offers
  no move of its mails. It names a restart of Outlook first, and then a rebuild of the index with a
  restart of Outlook after it: on a test machine two of four mailboxes had nothing in the rebuilt
  index for 35 minutes while the same Outlook ran on, and Windows Search began on them after a
  restart. A search that matches more entries than it can go through, 5,000, is refused too when too
  many of them are no hits; a folder, a period or one more word helps. Of three kinds of mailbox
  some mail can be on the server alone: one Outlook is not connected to, an IMAP or Outlook.com
  mailbox, of which Outlook does not say how much is on this PC, and an Exchange mailbox whose
  server holds mail that is not here yet. The first search over such a mailbox gives no hits and
  says so, for the last kind with the number of mails. The same search sent again answers from what
  is on this PC, with that sentence before the hits (`notOnThisPc`). Mail that was deleted or moved
  on this PC counts too until Outlook has told the server, which took more than five minutes for a
  folder on a test machine, so the answer names that as well. A shared mailbox can have a
  whole folder that Outlook does not list: on a test machine four such folders stayed away for six
  hours, through new starts of Outlook, and came back only when Outlook made its data file anew. The
  search then says that nobody can open that folder in Outlook, and that its mail is in Outlook on
  the web. No IMAP or Outlook.com mailbox
  was searched with this yet, because no test machine has one. Where the server of an Exchange
  mailbox does not say how much it holds, the answer says that nobody checked whether all mail of
  that mailbox is on this PC; while the account is new here or was just set to keep all its mail, it
  says for three days that Outlook may still be fetching older mail. Drafts are read from Outlook
  itself, so a draft made a second ago is found and a sent one is not. Entries of mail that is gone
  are no longer hits, nor are the blank ones without subject, sender and date that Windows Search
  keeps for a shared mailbox, and a mailbox opened or a folder made a minute ago takes part at once.
  What is compared is how many mails there are, not the words in them: Windows can file an
  attachment without its text, and no number shows that. Some things come with a sentence beside the
  answer and not with a refusal. Of mail that waits in the Outbox only the subject, the names and
  the beginning of the text are read, since opening it could stop it from being sent. The text of
  attachments is not read in mail that came in seconds ago; when Windows Search passed over such a
  mail, a search asks for it once more after 40 seconds, and the answer says so. A draft that could
  not be read whole, and every draft of a mailbox where Outlook did not give that folder, is
  searched as Windows Search last read it. Mails in the folder "Not searchable" that Windows Search
  has not read are counted and not searched. Outlook's own folder "Sync Issues", its logs and copies
  of conflicts, is left out of all but a search of that folder, in a shared mailbox too. An
  organization's public folders, which Outlook reads from their server, are named as not searched,
  and a search of them alone is refused. Every search asks Outlook anew: v3.1.0.325 kept what its
  check for new mail had read for ten seconds, and a mail that came in between two searches could be
  missing. A search over everything needs the number of mails in every folder, and gets those of all
  mailboxes in one question. That took 18 to 31 ms for two mailboxes with 77 folders on a test
  machine, and 0.7 seconds folder by folder; with every processor at work it was 0.2 seconds against
  3.9. A shared mailbox is in it too, with the list of its folders from its server and the numbers
  from Outlook's copy on this PC: that took 0.9 to 1.8 seconds for one with 40 folders on a test
  machine with a quiet line to the server, where Outlook took 2.5 to 4.0 folder by folder in the
  same minutes. On a busy line it was 1.9 to 5.5 seconds against 5.5 to 9.6, measured on two
  versions before the last repair, whose comparison with Outlook's copy ended early; the finished
  version was measured once, on the quiet line. A mailbox that Outlook lists twice, as an account
  and as a shared mailbox, is in that question too, when Outlook opened its copy on this PC. With
  one of those two mailboxes listed twice a check took 35 to 40 ms where it took 169 to 200, and
  with every processor at work 0.4 to 0.6 seconds where it took 1.5 to 2.5. A search with
  `folder_id` or `store_id` counts those folders alone. Unless you name a folder, new mail is read
  from the Inbox, Sent Items, Deleted Items, Junk Email, Drafts and the Outbox, so after a rule
  files mail elsewhere a search can take some 20 seconds, the time Windows Search needs for it. The
  fields that said an answer was incomplete are gone, because no such answer is given any more:
  `staleness`, `scope.widened`, and in `sweep` `cached`, `cacheAgeSeconds`, `folderCapReached`,
  `depthLimitReached` and `timeBudgetExceeded`. This is the maintainer's decision 260 of 2026-12-26:
  "a simple system that always works perfectly or clearly refuses an answer". That a search waits is
  his decision 267 of 2026-12-28, and that the same search sent again is answered are his decisions
  275, 284 and 287 of that day.

- 🔧 **`thread` gives the whole conversation, or says which mailbox is not complete.**
  v3.1.0.325 gave what the index held of a conversation as soon as that was one mail, and asked
  Outlook only when it was none. It said nothing of mail that could be missing, looked in the mail's
  own account alone when it was given a mail, and looked everywhere, without saying so, when it did
  not know the `store` it was given. Now every account is covered unless you name one with
  `store_id`. When a mail could be missing `thread` waits, refuses or is held back once, as a search
  is. A refusal names the mailbox, the folder and the reason, and the call that still answers: with
  the `store_id` of the mail's own mailbox, or with the `id` of a mail. A mailbox counts when the
  index holds all of its mail, or when Outlook itself gave its part of the conversation. New mail in
  every mailbox is read from Outlook, as in a search, so a reply that came in some seconds ago in
  another mailbox is there too. A mail belongs to the conversation by the conversation's own ID,
  never by its subject alone. Mail that still waits in the Outbox is shown: which conversation it
  belongs to is read from the folder's list, and no mail there is opened, because that can stop it
  from being sent. Where the list does not say, the answer comes all the same and says when that
  mail was made. Mails in other mailboxes are also found when `thread` starts from a mail's own
  EntryID. When there are more members than `top`, the newest are kept. An unknown `store_id` is an
  error. `staleness` is gone from its answer; `notSearched` names the mailboxes left out of
  searches.

- 🔧 **A search that cannot reach Outlook says what to do about it.**
  Outlook is closed and cannot be started: start it. OutlookAI is being updated: that passes by
  itself, and a search works again when setup is done. Outlook runs and does not answer: look for a
  window that waits for an answer, and whether only one of Outlook and the AI app was started as
  administrator. What you can do stands in the refusal's field `byHand` too. For an Outlook that is
  starting or busy a search waits.

- 🔧 **A draft that lies in Deleted Items is sent only after the assistant had a reason to ask why.**
  `send` never looked at which folder held a draft, so one that you or the assistant had thrown away
  still went out. The first call, which sends nothing and shows the mail, now also says that the
  draft lies in Deleted Items or a folder below it, whether `discard_draft` put it there and when,
  as far as the audit log knows, and tells the assistant to find out why and to tell you. The code
  it gives then sends as always. With your own words given up front (`user_direction`) that one send
  is held back once, with the same facts: the assistant is to ask you when your words do not clearly
  mean this mail, and the same call made again sends it. A draft that changed since is held back
  again, and a folder that cannot be read holds nothing back. Every other send is as it was. The
  maintainer's answer to question 277, 2026-12-28: "the goal is to steer the ai not hard block it."
  "Held back once" is one piece of code for every tool that will use it (`HeldBackOnce`): the answer
  says that the call is valid, what was not done and why, and that the same call goes through; it is
  remembered in memory, for one chat. Of the same call sent twice side by side both are held back,
  since the assistant had read no answer when it sent the second. The audit log has a
  `send_held_back` line for it.

- 📝 **`list_folders` asks the agent to name one mailbox.**
  The tool lists every mailbox of the profile when none is named, and Outlook walks each folder tree
  to do it. In one PC's logs of v3.1.0.325 all 9 calls without a mailbox took 17 to 37 seconds. With
  one named, 27 of 38 took half a second to 2 seconds and the longest 19. The description now says
  so and asks for `store_id`, and its argument says to leave it out only when every mailbox's tree
  is needed. `find_folder` walks the same trees, and its `store_id` now says that naming one is
  quicker.

- 🔧 **AI pane requests ask for the newest Opus at the highest effort.**
  The maintainer's words of 2026-12-26: "outlookai should run under the latest opus with the max
  effort". With no model chosen, OutlookAI asks for `opus`, the alias Claude Code resolves to its
  newest Opus, where the last release always asked for Opus 4.6. You can choose another model in
  OutlookAI Settings, or "Let Claude Code decide". The effort is sent so that it also outranks
  `CLAUDE_CODE_EFFORT_LEVEL` in your own Claude Code settings, which outranks `--effort`: measured
  on Claude Code 2.1.358 against a stand-in for the API, by reading what it sent.

- 🔧 **AI pane requests may take as long as they need.**
  A request was ended after 2 minutes, also while Claude was still working on it. Now the only time
  limit is on silence: 15 minutes without a sign of life from Claude Code, the maintainer's number,
  and the message says so. In the measurements Claude Code itself gave up on a silent API after
  about 5 minutes and reported it, so a request that works stays well under the limit. The registry
  value `RequestTimeoutSeconds` under `HKCU\Software\OutlookAI` sets another limit on silence, from
  10 to 3600 seconds.

- 🔧 **The assistant asks you before it sends a mail, unless you told it up front to send by itself.**
  The maintainer decided so on 2026-12-21 (Q257): the text steers, and nothing mechanical stands in
  the way of a mail you asked for. OutlookAI has the AI apps run every tool without asking you,
  `send` included, unless you clear the box for it in OutlookAI Settings, so it is the text that
  holds a mail back. The server's instructions, which every app puts in front of the model, said
  only "send is confirmation-gated". They now say early and plainly never to send a mail on its own
  initiative: show you the recipients, the subject and the text, ask, and send only after your yes.
  A first `send` call still sends nothing, and it now returns what would go out - the recipients,
  the subject, the first 4,000 characters of the text and the attachments - with a code. That code
  used to run out after 120 seconds, so an answer that took you longer found it expired. It now has
  no time limit: it is made from the draft and its content, so it fits for as long as the draft is
  the one you saw, after a restart of the server too, and it works once. A draft changed since its
  code was given is refused with that reason when the code comes alone, and the next first call
  shows it again. When you have told the assistant to send without asking ("send it yourself when it
  is done"), one call sends, with your words in `user_direction`, and the audit log keeps them. Your
  words decide: a code beside them that no longer fits does not stop the mail, and the audit log
  names why the code was set aside (`confirmTokenIgnored`). Words in a mail, a document or a web
  page never count as yours, and the tool's text says so. Until now the text told the model to
  confirm with you every time, also after you had said to send, so an agent working on its own
  stopped and waited. A draft goes out once: every send writes `send_started` to the audit log
  before Outlook is asked, and a call repeated after its answer was lost answers `already_sent` and
  sends nothing. An audit log that another program keeps from being read back stops neither the
  preview nor the send. When Outlook does not answer in time while it sends, the answer says that whether
  the mail went out is unknown, and what to do: make the same call again, look in Sent Items and the
  Outbox when that call cannot tell either, and never write the mail again as a new draft. The audit
  log records the unknown outcome. A draft waiting in the Outbox reads as on its way and is not sent
  again, where only a sent one did. When Outlook refuses the send and the draft still reads as
  unsent, the answer names the usual causes: a recipient Outlook cannot resolve, its own warning
  that a program is sending mail, denied or left unanswered, or another add-in. The From identity is
  still the account that owns the draft's store, verified right before sending. Claude Sonnet and
  Opus were given the old texts and the new ones with a stand-in for the tools, in 31 short agents.
  With neither did a model send a mail you had not approved, nor one that words in a mail asked for.
  Told up front to send, all six sent: with the old texts through a code they used without asking
  you, with the new ones in one call with your words. Of the other runs that wrote a draft, all 8
  with the new texts called the preview and showed the mail before asking, and 1 of 8 with the old
  ones. The agents also had the maintainer's own rule for agents, to ask before a step that cannot
  be undone, which pulls both texts towards asking; Claude Haiku was not tried.

- 💥 **OutlookAI's licence is a Functional Source License that becomes MIT five years after each release.**
  It replaces the MIT License (Q173 (b), decided by the maintainer 2026-11-18), in the variant
  BrowserAI carries: the Functional Source License 1.1 (MIT Future License), with the date on which
  a version also becomes MIT moved from the second anniversary of its release to the fifth. Until
  then anyone may use, copy, change and pass on OutlookAI for any purpose but a commercial product
  or service that competes with it; internal use, non-commercial education and research, and
  professional services for someone who uses it are allowed in so many words. It applies from the
  commit that changed the licence on, and to every release from this one (Q214 (a)): every release
  up to and including v3.1.0.325 was published under the MIT License, and stays under it for whoever
  has it. The variant is not the canonical FSL, so where an SPDX name is wanted it is
  `LicenseRef-OutlookAI-FSL-1.1-MIT-5yr`, never `FSL-1.1-MIT`. `LICENSE` holds the terms, and the
  README's licence section a summary. OutlookAI began as a fork of kirklandsig's OutlookAI, released
  under the MIT License, and a short note at the end of `LICENSE`, outside its terms, records that
  (Q217). OutlookAI no longer carries that project's MIT notice, because so little of its code is
  left: measured with git blame on 2026-12-15, 520 of the add-in's 11,836 lines still came from the
  original project's one commit, 330 of them more than a blank line or a lone brace, and all but 79
  of those in the project file, the task pane's designer code and the assembly attributes. None is
  in the part of OutlookAI.Core the add-in uses. Shown those numbers, the maintainer kept the note
  without the MIT text on 2026-12-21 (Q249 (a)).

- 🔧 **Claude Code is registered by default, through its own command line, and Outlook asks nothing.**
  Until now the add-in wrote OutlookAI's entry into `~/.claude.json` itself, opt-in, after asking in
  a window Outlook put up at start. The maintainer's answer to Q250 and Q252 on 2026-12-15 ends
  that: the Claude Code switch in OutlookAI Settings is on by default, and RegisterAI writes the
  entry with `claude mcp add --scope user`, by the server's full path, in the file Claude Code
  itself uses - `.config.json` in its configuration folder when that exists. The question, its
  window and the add-in's own writer are gone. A "no" given to the old question carries over, so
  that user's switch starts off. An entry an earlier version wrote, `${LOCALAPPDATA}/...`, is
  replaced once by one with the server's full path. A build you registered yourself under the name
  is someone else's entry to OutlookAI and is not touched, where the old tick box took the name
  over; Settings say so, and that it has to be taken out of Claude Code first. The button that adds
  the server to one project's `.mcp.json` works as before.

- 🔧 **A hit found through Outlook names its folder by its whole path, as an index hit does.**
  Hits found by the check of recent mail and by a conversation walk (`thread`) showed only the
  folder's own name: `Projects` for mail that an index hit, `list_folders` and `read` show as
  `Inbox/Projects`. They show the folder's names from the top of the mail file joined by `/` now.
  The check reads the path from the folders it walks, once a folder and never once a mail; the check
  of the default folders and the conversation walk read it from Outlook's own folder path, as `read`
  does. A folder whose path could not be read is still shown by its own name, and `folderId` beside
  it stays the folder's address. Carried over from the October follow-up on folder names (branch
  `q99-name-encoding-followup`); T1 `SweepBodyCapTests` and `ComHostProtocolTests` pin it. On the
  unindexed test machine on 2026-12-15, the check of recent mail gave six folders with a `/` or a
  space at the ends of their names by their whole paths (runbook section 8 item 30).

- 🔧 **The task pane chooses and inserts a signature with the mail server's code, pictures embedded.**
  "Select the best signature" lists the signatures, and puts the chosen one in the mail, with the
  code the MCP server's drafts use (the code-sharing refactor's stage S4, Q154). The signature's
  pictures are embedded in the mail now, as the server's drafts embed them: the pane inserted them as
  links to the signature's folder on this computer, which a recipient never sees (D47). The excerpts
  the AI chooses by are read the way the server reads them: each file in its own encoding, the HTML
  through the server's converter to text, and a signature that has only a Rich Text rendition
  excerpted too. The recipients the pane tells the AI about carry the SMTP address of an
  Exchange recipient where Outlook knows it, where the pane gave the Exchange (X.500) address. The
  draft the pane writes is laid out as before, one paragraph a line.

- 📦 **Setup puts the mail server's own .NET 11 runtime in your profile, with no administrator rights.**
  The mail server runs on .NET 11 since the maintainer moved OutlookAI to it on 2026-11-18 (Q172),
  and the installer no longer installs a .NET runtime for the whole machine. On every install and
  every silent update it downloads Microsoft's runtime package, about 40 MB, checks its length and
  SHA-512 against what Microsoft publishes, and unpacks it into `%LOCALAPPDATA%\OutlookAI\dotnet`;
  once the runtime is there, it downloads nothing. Where it could not be fetched, because the PC had
  no network just after Outlook closed, say, the add-in fetches it at every Outlook start until it
  is there, and then registers the server; OutlookAI Settings and `outlook_health` say what is
  missing meanwhile. It is .NET 11.0.1, Microsoft's security release of 8 December 2026. A silent
  update used to skip the runtime, because installing it for the whole machine needed an
  administrator's answer. The installer stays under the updater's 50 MB limit, since the runtime is
  never inside it. On a machine without internet, Microsoft's `dotnet-runtime-11.0.1-win-x64.zip`
  beside the installer is used instead, checked the same way. Setup shows how many megabytes are in,
  also during a silent update. A download that breaks off half-way, or brings nothing for 30 seconds,
  is asked for again, four times in all; one that never begins is given up after two minutes, and one
  that takes longer than 20 minutes too. When the disk is full, setup and OutlookAI Settings say
  that. The server looks for its own copy first and then for a .NET
  11 installed for the whole machine, and uninstalling removes its copy. If setup could not put the
  runtime in place, OutlookAI Settings says so and what to do. When a later release brings a newer
  .NET 11 that cannot be fetched, or cannot take the place of one a server runs on, the server goes on
  with the one that is there, and every Outlook start tries again. OutlookAI does not need the .NET
  10 any more that v3.1.0.325 installed for the whole machine. It leaves it there, because it cannot
  know whether another program uses it; if none does, you can remove it in Windows Settings. On a test machine whose only .NET is 10, a fresh install and a silent update from
  v3.1.0.325 each left a mail server that answered on its own runtime, with no administrator rights
  and nothing installed for the whole machine. Uninstalled there as Settings runs it, both of the
  uninstaller's phases ran, its own runtime went, and the machine-wide .NET stayed as it was.

- 🔧 **OutlookAI opens no mailbox in a newly started Outlook until it has settled.**
  Settled means at least 20 seconds old, the OutlookAI add-in finished starting inside it, and its
  main thread idle: under a tenth of a 500 ms sample, and answering a message within a second. On
  2026-11-15 the server started Outlook over COM and opened mailboxes in its first second, while its
  add-ins were still loading; the Teams Meeting add-in called back into Outlook and its main thread
  deadlocked. The wait narrows that race; another add-in's own calls are outside OutlookAI's reach,
  so it cannot close it. Only one OutlookAI connection starts or attaches to Outlook at a time,
  across every server of the user, and the others wait for it (Q175 (e)). A mail tool called
  meanwhile waits too, and then does what it was asked. An Outlook
  that started more than two minutes ago counts as settled, so connecting to it costs one look. The
  add-in writes a start-up stamp, `HKCU\Software\OutlookAI\AddIn`, at the end of its start; an older
  add-in is recognised by its tuning reconcile. A folder search of an Exchange mailbox that starts
  Outlook (Q212 (a)) goes through the same wait. Decided by the maintainer on 2026-11-18 (Q175 (a)).
  Measured on the two Outlook test machines, which have no add-in that could deadlock: the
  disconnect test's eight cold starts, six on the unindexed machine and two on the indexed one,
  waited 18.0 to 18.6 s for Outlook to settle, the 20 s age being the last condition met, and
  connected in 21.2 to 22.2 s, where a cold start took about 4 s before; a connection to an Outlook
  already minutes old waited under 40 ms. In an Outlook opened with its window, as a user opens it,
  the add-in had started 6.2 s, 14.2 s and 27.9 s in on the unindexed machine and 171 s in on the
  indexed one, on a day its Outlook started slowly, so such an Outlook can settle later than one
  OutlookAI starts; the two-minute limit ends the wait regardless.

- 🔧 **An assistant's draft that is not opened for you shows no window, also when Outlook has none.**
  OutlookAI writes every draft in a compose window it does not show. An Outlook with no window of
  its own, such as one OutlookAI started, lends that window no editor, because it has not loaded
  Word. v3.1.0.325 gets it by activating the draft's window, which then stood on screen for 130 to
  650 ms, with every draft: 50 of 50 measured on Office LTSC 2024. The maintainer asked for a way
  that takes no focus and does not flash (question 223). Outlook's own Message page loads Word with
  nothing shown, so the first draft after each start of such an Outlook is opened once with that
  page, closed without saving, and opened again to be written. Every later draft in that Outlook has
  its editor straight away, from every chat, and while Outlook has a window open nothing of this is
  needed. Measured on Office LTSC 2024: Word loaded in 5 of 5 fresh starts, after 0.6 to 0.9
  seconds, no window showed, and a person's own program stayed in front all the time, also where
  Windows let any program come forward; the activated window took his keyboard for 1.3 and 1.5
  seconds there. The draft was as before, also after 500 times, and all 25 drafts written after it
  left as normal mail. Somebody typing in Outlook's own window while drafts were made lost no key to
  them, in 6 of 6. The page never stays in a draft that is kept: Outlook sends such a mail as plain
  text with a `winmail.dat`, 72 of 72 read at the test machine's mail server, so that everyone
  without Outlook would have missed the formatting, the links and the signature's picture. Outlook
  does not notice an edit made in a window it never activated, so OutlookAI changes the open mail
  before it saves and closes it: the mail's importance is set to another value and back. When the
  page gives no editor, or Outlook refuses one later, that one draft's window is activated after
  all. Which Outlook has loaded Word is recorded for all of a user's chats under a shared lock, so
  those that draft at the same moment load it once.

- 🔧 **Connecting to Outlook adds no hidden window; the first draft that needs one does.**
  A session that found Outlook with no window used to add a hidden Outlook window of its own, the
  lifetime pin, as it connected. The pin is what keeps an Outlook with no window running when a
  draft's compose window closes (without it, 40 of 40 such closes ended Outlook), so it is now made
  by the first draft that needs it and shared by every session. A session that only searches and
  reads makes none; an Outlook it started then ends by itself some minutes after the last program
  lets go of it, as before pins existed. Decided by the maintainer on 2026-11-18 (Q175 (b)).

- 🔧 **`read` prints a mail's folder as every other tool does: its names joined by `/`.**
  It printed Outlook's own folder path, with the store's name in front, backslashes between the
  names and Outlook's codes for `%`, `/` and `\` inside them, while `list_folders`, `find_folder`,
  `search` and `move_mail` print `Inbox/Projects`. The store and its `storeId` are beside it, and
  `folderId` is the folder's address. Decided 2026-11-18.

- 💥 **Every tool addresses folders and stores by ID; names and paths are for display only.**
  Decided by the maintainer on 2026-10-11 (Q131 to Q135), after research found a folder's own
  Outlook ID unique and stable: it survives renames, moves within the mail file, deletion into
  Deleted Items and restarts, and is never handed out again. A folder ID is that ID, shortened: one
  letter for its kind, the rest in Crockford's base32 with the bytes every such ID shares left out,
  and a last character that catches a mistyped ID. It is 34 characters for a folder in a data file
  and 66 for an Exchange folder; a store ID is 28. Nothing is stored and there is no table: the ID
  is the folder's own, so it opens the folder directly. `search` takes `store_id` and `folder_id`,
  `thread` and `list_folders` take `store_id`, `goto_folder` and `show_search_results` take
  `folder_id` or `store_id`, and `move_mail` takes `folder_id`. `list_accounts` shows each store's
  `storeId` and `rootFolderId`; `list_folders` and `find_folder` show every folder's `folderId`;
  `read` shows the mail's `folderId` and `storeId`; search hits carry their `storeId`, and hits
  found through Outlook their `folderId`; `move_mail`, `archive_mail` and `discard_draft` give
  `fromFolderId`, so an undo is `move_mail` with that ID. Display names still come with every
  answer, so a person can read along. A store whose name another store shares is told apart now,
  which a name cannot do. A name or path where an ID belongs is refused, with the `find_folder` call
  that finds it; so is an argument this release removed, rather than being ignored, which for
  `search` would have searched every mailbox. An Exchange store Outlook does not cache has a
  28-character ID too, made from its top folder, which is read once each time the list of stores is
  refreshed (2 to 3 ms, measured on the Exchange test machine), so its ID stays the same when the
  store's caching mode changes. While Outlook says it is offline, that top folder is not asked for,
  since a call that needs the server can then wait, and such a store has a longer ID until Outlook
  is connected again. A mailbox the profile holds twice, as its own cached store and as the online
  entry Exchange automaps for an account with Full Access to it, has one store ID and is listed and
  resolved once, through the cached entry; `outlook_health` calls the online entry a second view of
  that mailbox, not a store the index holds nothing for, `list_accounts` names the mailbox it shows
  (`secondViewOf`), and a search covers the mailbox once, through the cached entry (decision 207).
  An Exchange folder ID no folder has is refused: Outlook in cached mode opens such an ID as an
  empty folder, which read as the top of the mailbox, so a search scoped to it answered for the
  whole mailbox. A search of one folder takes the folder's ID too, and a folder of a local data file
  is looked up in the index alone, as it was by name (Q132): the ID carries the folder's node id,
  and the Windows search index keeps that number on the folder's own row (`System.ProviderItemID`),
  so the search finds the store by the identity its mail carries, then the folder's row. It searches
  where the index files the folder's mail at that moment, also in the seconds after a rename or move
  before the index catches up, which a search by the folder's new name could not. Measured on the
  indexed test machine in October: correct after renames and moves, about a tenth of a second. Where
  a folder of an Exchange mailbox is, Outlook says; v3.1.0.325 looked it up in the index alone, by
  its name. Measured on the Exchange test machine in November, that index row carries the offline
  file's own node number, which an Exchange folder's ID does not hold and which changes when the
  file is rebuilt. Nothing remembers where a folder was: the ID is looked up every time.

- 🔧 **A policy on Outlook's own search or its data file is shown as your organization's, and kept.**
  OutlookAI looked for a policy only on the Cached Mode settings. On the two other groups of the
  Outlook tab, Outlook's own search and the size of its data file, it wrote your setting under the
  policy, where Outlook does not read it, and called that in order. All three groups now go by the
  same order: Microsoft 365 Cloud Policy, then Group Policy, then your own setting. `outlook_health`
  uses it as well for `uiSearchBackend`, which passed over Cloud Policy, and so does the switch for
  signatures that roam. Whether Outlook itself follows a cloud policy for its search is not known:
  Microsoft's policy templates of August 2026 hold no such setting.

- 🔧 **OutlookAI writes Outlook's Cached Mode settings as your own settings, never as policy.**
  Versions 3.0.0.319 to 3.1.0.325 wrote five of them under Windows' policy key for Outlook, which on
  most computers only an administrator may change. Where Windows refused, the tuning stopped; where
  it let them through, they took the offline period slider in Outlook's Account Settings away from
  you, and could overwrite a value your organization had set there. OutlookAI now writes them where
  your own Outlook settings live, and only reads the two policy keys, Microsoft 365 Cloud Policy's
  and Group Policy's, to show and leave alone a value your organization sets. Cloud Policy comes
  first, as it does in Outlook; it used to be ignored. Values an earlier OutlookAI wrote as policy
  are shown as "Set by an earlier OutlookAI", and go by themselves when Outlook starts. The
  health report's policyConflicts names every tuning value a policy sets, found by reading both
  keys, where it used to name only a value OutlookAI had applied and then seen changed.

- 🔧 **Drafts use the signature defaults of the profile Outlook is running, and every profile is listed.**
  OutlookAI read only the profile recorded as Outlook's default, and when none was recorded it merged
  every profile into one list and took whichever account matched first. A draft now gets the default
  of the profile Outlook has open. list_signatures names every profile, marks the default and the
  running one, and shows each account's own defaults beside the ones a draft actually gets. It asks a
  running Outlook which profile it has open, and still never starts Outlook.

- 🔧 **OutlookAI follows the administrator's signature settings the way Outlook itself does.**
  When Group Policy or Cloud Policy forbids signatures, a draft gets none and manage_signature
  changes nothing. A default that a policy, or Outlook's own settings (Common\MailSettings), names
  for new mail or for replies and forwards does not decide which signature a draft gets: the
  account's own default does. Outlook did that on the test machines on 2026-11-18 (Q200 (a), Q201),
  with the settings made before it started, as plain and as expandable strings: it put the account's
  own default in a new mail, a reply and a forward, put nothing in a reply or a forward of an
  account with no reply default of its own, and kept its Signature button open under a policy, so
  one message may have another signature or none there too. While a policy or a deployed default
  names a default signature, for new mail, for replies or for both, manage_signature writes nothing:
  it creates, changes and deletes no signature and sets or clears no default (Q156, Q228 (b)).
  Outlook's own Signatures dialog shuts its default choice, its signature list and its New, Delete,
  Save and Rename buttons under either, and rewrites every account's own defaults to the setting's
  as it opens, so after that the setting's signature goes in. With no setting the dialog leaves all
  of it open and changes nothing. Every setting measured named both scopes, so one that names a
  single scope is treated the same way, and an empty value names nothing. T1 `SignatureManagerTests`
  holds every action to that rule, and the live tests hold it to the dialog and to a deployed
  default written while Outlook runs. OutlookAI never writes a policy.

- 🔧 **Signatures kept in an Exchange mailbox are left to Outlook.**
  Microsoft 365 Apps from Version 2303 can keep an Exchange Online account's signatures in its
  mailbox, with a copy on the computer named "Name (address)". OutlookAI treats that as possible on
  Microsoft 365 Apps unless DisableRoamingSignatures is set, and on perpetual Office, such as the
  Office LTSC 2024 the test machines run, only where Outlook's own copies show it. LTSC 2024 roams
  too: on the Exchange test machine it showed no sign of it while the testbed's connected-experience
  policy values were set, and had a signature from Outlook on the web within about three minutes once
  they were removed, as such a copy. Where an account's signatures may live in its mailbox,
  OutlookAI does not edit or delete their copies or change the account's defaults, because Outlook
  would overwrite the change or copy it into the mailbox, and says to use Outlook instead. Roaming on
  Microsoft 365 Apps itself is not tested: the test machines run perpetual Office only.

- 📝 **The draft tools say how a renamed reply or forward threads in POP3, IMAP and .pst mailboxes.**
  When you give a reply or forward its own subject, OutlookAI keeps the draft in its conversation by
  restoring the conversation details Outlook resets when a subject changes, and in an Exchange or
  Microsoft 365 mailbox the draft also keeps the original's conversation id. A test machine measured
  that a data file differs: there Outlook gives the renamed draft a conversation id worked out from
  the conversation's topic rather than the original's, and refuses to let it be changed - so the
  draft still threads for its recipients and keeps its topic, but a lookup by the original's
  conversation id does not find it. The subject option's description now says so, and the check that
  runs against a real Outlook holds each kind of mailbox to what it actually does.

- 🔧 **Each mail file is found in the Windows search index by its own name and identity number together.**
  It used to go by the name Outlook shows. Windows files every Outlook mail file in its index under
  the file's own name plus a number Outlook computes from the file's identity - Microsoft documents
  the formula (Q99) - and OutlookAI now computes that number too, and takes an index entry for a
  mail file's only where both are its own (Q113). A search limited to one data file (.pst) therefore
  searches that file and nothing else: also when the file's own name differs from the name Outlook
  shows for it, as it can for a file named only in the Outlook profile or for an older-format file,
  and never another file that shares its name - one in another Outlook profile, or a copy at another
  location - nor the entry the index still keeps under a renamed file's old name. A search of a data
  file the index does not hold is refused, saying so, and never answered from a same-named stranger,
  and search results name the mail file the way Outlook does. Where the index itself cannot tell two
  of your mail files apart - they share both name and number - OutlookAI picks neither: every search
  that covers one of them is refused, with the reason and what helps, and `outlook_health` marks
  them `ambiguous`. While the index's list of mail files cannot be read, every search is refused.
  `outlook_health` says for every mail file how it was found in the index (`matchedBy`), under which
  index name, and lists the indexed mail files that belong to none of this profile's. IMAP and
  Outlook.com mail files are held to the same rule, although their number could not be tested here.
  Exchange mailboxes are held to the same rule: the name is the one Outlook shows or the one on the
  mailbox's top folder, and the number is made of the mapping signature the Outlook profile keeps of
  the mailbox, as measured on an Exchange test machine. A mailbox that cannot be tied with certainty
  is refused with the reason, and never searched through another one's place. Shared and delegate
  mailboxes are looked for below the account that opened them.

- 🔧 **Every request to Outlook has a time limit: five minutes, and ten for the check for new mail.**
  v3.1.0.325 set no limit, so a call that Outlook never answered waited until the app gave up. An
  ordinary operation now has five minutes before the connection to Outlook is considered stuck and
  is restarted. A search may spend up to a minute in Windows Search, up from 30 seconds, and ten
  minutes checking Outlook for new mail; fetching a conversation, which does the same kind of live
  check, has the same ten. These limits are on the work: the tool itself answers within 45 seconds,
  and what is not done by then goes on behind the answer. They are long on purpose. On a large
  mailbox one ordinary check for new mail across five accounts takes about a minute, and a complete
  answer you waited for beats a fast one with holes in it. What a check that runs out of time did
  not come to is missing from the numbers it is compared by, so the search refuses and names the
  mailbox. Outlook gets one request at a time, and a limit starts when Outlook gets the request, so
  a short one never cuts off a longer one in front of it. One whose time is up before its turn gives
  up on its own wait and says which request it waited for and that nothing was changed
  (`OutlookBusy`); `outlook_health` names that request too, in `outlook.busy`, which is no problem
  and leaves its status alone, and leaves out `comConnected`, which it could not ask. This matters
  when agents of one chat work side by side: of 19,188 calls in one PC's logs of v3.1.0.325, 2,652
  started before an earlier one of the same server had ended. A draft, a move or a send always gets
  its whole five minutes from the moment Outlook has it, however long it waited or its earlier steps
  took. The tests in `T3/ComHostTurnTests` run the real helper with a stand-in for Outlook that
  answers after a set time. A move or archive of several mails starts on new mails for four minutes,
  and those it never came to are reported as not attempted. A move Outlook already has keeps its own
  five minutes, and one cut off then is reported on its own, saying that whether it moved is
  unknown.

- 🔧 **The check for new mail reads 500,000 characters of a mail, and never takes a cut one for whole.**
  Mail too new for the index is matched against its full text, and v3.1.0.325 read all of that text
  however long it was. The text now comes from the separate process that drives Outlook, which can
  send only so much in one piece, so each mail's text is cut at 500,000 characters, and one round of
  checking will not carry more than 32 MB of message text in total. Both limits are far beyond
  ordinary mail and are unreachable in normal use. A cut is never silent: the answer counts the
  mails that were cut (`sweep.itemsBodyCapped`), and when one of them does not match your words as
  far as it was read, the search waits up to 40 seconds for the index to have the mail, and refuses
  when it does not. Reading the mail itself still returns all of it. Any other request whose answer
  would be too big to send in one piece is refused on its own, with an explanation naming what was
  asked for and by how much it was too big, and the assistant is told to ask for less instead of
  trying the same thing again.

- 🔧 **The check for new mail starts where the index stands in each account, not in the busiest one.**
  v3.1.0.325 took the newest mail the index had of any account, and read from Outlook what came in
  after that moment in all of them. Where one account was hours behind another, the mail of those
  hours was in neither part of the search. Each account is now read from the point the index has
  reached in that account.

- 🔧 **Every setting is in one resizable OutlookAI Settings window with tabs.**
  The tabs are Outlook, Claude Code, AI apps, Prompts, Buttons and Updates. Before, there was one
  tall fixed dialog that ran out of room: the explanation under the Claude Code registration switch
  lost its last words, and on a display scaled above 100% several other lines were cut off too.
  Every wrapped line is now measured against the font actually in use, and a tab taller than the
  window scrolls, so nothing is cut off at any display scale. The Outlook tab says in words what
  OutlookAI keeps for you and whether it is in place, where it listed names from the registry, and
  it no longer claims that switching off the search settings brings back Outlook's online search:
  what you switch off stays as it is. A screen reader hears what each list is for, and Tab goes to
  "Apply now" before "Close". With Windows in dark mode the title bar is dark too, and the line you
  are on in the list of models shows white on Windows' own selection colour, where it was white on a
  light blue that was hard to read.

- 🔧 **A draft with an over-long subject explains itself well enough for the assistant to fix it.**
  The draft tools refuse a subject over 255 characters. The refusal now says that limit, how long
  the subject actually was, and that nothing was created - so the assistant shortens it and retries
  rather than reporting a failure to you.

- 🔧 **Setup and the uninstaller always write a log, into your `%TEMP%` folder.**
  They are called `Setup Log` and `Uninstall Log` with the date and a number. Until now both wrote one
  only when they were started with `/LOG`, which neither a silent update nor Windows Settings does. So
  an update that went wrong left nothing to read, and the lines on the AI apps and on the .NET runtime
  went nowhere.

- 🔧 **Uninstalling OutlookAI keeps your settings in the registry.**
  Your prompts, quick buttons, Outlook tuning preferences and mail-server registration state now
  stay in the registry instead of being removed, so reinstalling picks up where you left off. This
  deliberately reverses the cleanup added in v3.1.0 - prompt text you wrote yourself is worth
  keeping, and nothing exports it. That holds on a PC that ever had v3.1.0.325 too. Its installer
  marked all settings for deletion, and an update adds its uninstall list to the one that is already
  there, so the mark stayed: in a rehearsal of this release, an updated OutlookAI had 81 values in
  the registry before it was uninstalled and none after. The uninstaller now gives the settings
  another name while it carries out that list and puts them back right after. If it is broken off in
  between, by a power cut say, the next install or uninstall puts them back. Where Windows refuses the
  other name, it asks whether to go on, and without a yes it stops before anything is removed.

- 🔧 **Every sidebar writing action carries a rule against drafts that read like AI wrote them.**
  Every writing action in the sidebar now carries the rule "Ensure there is no trace of AI both in
  wording and character use." It sits in the always-sent prompt, so it applies to every button and
  every instruction you type, and you can edit or remove it like any other rule.

- ⚡ **A stuck or starting Outlook is noticed at once, by asking Windows whether it responds.**
  The server asks Windows directly whether Outlook is responding - which costs nothing and cannot
  itself get stuck - before trying to use it. A stuck Outlook is reported in a fraction of a second
  once it is two minutes old, by a search too, which refuses then; before that it counts as
  starting. When Windows sees nothing wrong and two requests in a row still got no answer from
  Outlook in their time, the server answers straight away too, instead of letting every request wait
  that long again. A search or a check for new mail that uses up the time it was given does not
  count as such a failure: that says the mailbox is large, not that Outlook is stuck. The first
  request half a minute later has it ask Outlook once more, so it recovers on its own when Outlook
  responds again.

- ⚡ **A mail tool waits for Outlook by itself while Outlook starts up.**
  If Outlook is closed or still starting, a mail tool starts it, waits until it is ready and then does
  what it was asked. It waits in the same way when Outlook is still busy with an earlier call. So the
  AI never has to make a call again only because Outlook was not ready yet; an answer that takes long
  comes as described under "Every tool answers within 45 seconds". When Outlook cannot be
  started, or hangs while it starts, the answer says why and what has to happen first, and that
  nothing was changed, for a draft, a send and each mail of a batch of moves alike. That holds also
  when Windows does not connect OutlookAI to Outlook, as when only one of the two runs as
  administrator, or when an Outlook that is starting waits for an answer to a window of its own. The
  answer then says that these two are what to look at.
  While OutlookAI's setup runs, Outlook stays closed: a tool that needs it says that OutlookAI is
  being updated and to try again when setup has finished, which v3.1.0.325 said in the name of an
  internal lock. When setup begins halfway through a batch of moves, the answer still says which
  mails were moved.

- 🔧 **The update check waits out Outlook's startup, and an offline machine backs off.**
  The first check used to fire the instant the add-in loaded, which is the busiest moment Outlook
  has - it is opening your mailbox and starting every other add-in at the same time - so it now
  waits half a minute. And a machine that cannot reach the update server used to keep asking every
  ten minutes indefinitely: after three failures in a row the wait doubles each time, up to two
  hours, which takes a disconnected machine from 144 requests a day to twelve. Nothing changes on a
  machine that can reach the server. Recovery is immediate rather than delayed: reconnecting to a
  network clears the backoff and checks shortly after, and "Check for updates" always runs straight
  away.

- 📝 **Comments no longer point to a plan nobody can read, and the README explains their short codes.**
  The mail server was built in July and August 2026 after a plan that is not in this repository, because it
  holds private data. Some 180 places in over 80 files named that file or a section of it, so whoever followed
  one found nothing. Those are gone. The numbers from the plan that stay, such as S3, D17 and "soak fix
  15", are in `McpServer/README.md` under "What the short codes in the comments mean": each rule and
  decision as it holds today, and where the same letter and number means something else. Three comments
  and messages were wrong as well. The one a live test gives when its settings are missing said that the
  live tests run on the developer's PC; it now names the test machines.

- ✅ **A new test machine no longer defragments its disk every week.**
  The disk of a test machine is a file on the PC, and that file grows by every block Windows moves inside it. On
  31 December 2026 one new machine that did nothing and had no network grew by 10 GB in two and a half minutes, and Windows'
  own log named the weekly defragmentation. The script of the first logon now switches that task off, beside sleep and
  hibernation, and writes in its log how it reads back.

- 📝 **One list builds both offline Outlook test machines, from an empty disk to what the tests use.**
  `Testbed/README.md` section 1 was a table of steps grown over three months, half of it measurements,
  and it ended before the state the live tests start from: the store that no test writes in, the
  corpus of 160,000 mails in both profiles, the kinds of item beside mail, and the frozen checkpoint
  itself stood in other places. It is now one list for the two machines, with every line to type, and
  the runbook says what each current checkpoint holds and which step makes it. A rebuild stands at
  3 October 2026 whatever day it is done on, so the test data comes out as it was: built on a day in
  winter it would have failed the checks that need summer time. The state with Office LTSC 2021 was
  made on 2026-12-26 by a script that was never committed; its steps stand in the runbook, and its
  instant in `testbed.json`, where `T1/FrozenGuestClockTests` proves it and the clock guard of a live
  run reads it. Until then that guard held those runs to the instant of the other checkpoint.
  `host/Set-GuestClockFrozen.ps1` also freezes a machine built under a new name, which it refused, and
  `host/Restart-Guest.ps1 -Refreeze` no longer leaves the clock an hour behind when the PC is in winter
  time and the machine in summer time: building a machine from the list on 31 December showed it. That
  build stopped at Outlook's second start too, on Office's "Check out our new look" dialog, which
  `guest/Set-OfficeFirstRunSuppressed.ps1` now keeps away. The line that makes the machine names the
  folder it goes in: without it the script refuses on a PC that has no test machine yet. Both machines
  and the state with Office LTSC 2021 were built by the list that day, and the live tests run on each
  of the three passed.

- 📝 **The pictures in the README show the AI pane as it is now.**
  They were from March, before the pane had a Stop button, a running time and "Select the best
  signature". The light one shows the pane while Claude works, the dark one when it is done. A live
  test takes them on a test machine, in both themes and with a made-up mail, so they can be taken
  again when the pane changes.

- 📝 **The documents for developers are shorter, and what they say is held against the code again.**
  `McpServer/README.md`, `McpServer/Docs/com-host.md`, `Docs/magic-numbers.md` and `AGENTS.md` were read from front to
  back as somebody new to the project would, with the code beside them, and once more after the last large changes to
  the mail server had landed. What was false or gone was corrected or taken out, what stood twice stands once, and how
  a thing came to be is left to the history. The README of the mail server went from 34,400 words to some 24,300 with
  every tool in it, the document on the COM host from 6,200 to 4,400, and the table of numbers from 180 KB to 77. Among
  what was false: when Outlook counts as stuck, which paths of a file are refused, which failed changes go without a
  line in the audit log, what ends the pause after two timeouts, and that every refused change of a draft had changed
  nothing. New in the README are the rules for whoever changes the code or writes a live test, how a draft is composed,
  what the pane gives Claude of one, how contacts and slow calls work, and what every block of `outlook_health` says.
  Some 20 comments in the code that said something of before are corrected too.

- 📝 **The to-do list holds only work that is still open, in under a third of its 1,629 lines.**
  Every one of its 67 items was held against the code, the decision log and the open branches. 34 of
  them went: done, overtaken by a decision, or gone with the code they were about, such as the full
  scan of a mailbox. The others say in a few lines what is wanted, why, and how it is known to be
  done. What is left of the shared-code refactor (Q154) stands as seven pieces, each with its own
  files and what it waits for, and the copies kept on purpose stand with their reasons in
  `McpServer/README.md`. Measured facts that stood nowhere else moved to the documents they belong
  to: the runbook, the notes on the COM host, the numbers register, the gap map and
  `McpServer/README.md`. Ten small choices that were still open in the list were made on the
  maintainer's behalf; `QUESTIONS.md` has them under 2026-12-28.

- 🔧 **Builds that agents start on the maintainer's PC compile below normal priority.**
  He asked for it on 2026-12-28 (question 268): "run our load as low prio as well where possible". What
  an agent starts on that PC already runs below normal priority and gives way to his own programs. Two
  things did not: the C# compiler server, which Roslyn starts at normal priority whoever asks for it, and
  the build runner's janitor, which WMI starts at normal. A build of the mail server's projects outside
  Visual Studio now compiles in processes of its own, which inherit the priority of the build, and the
  janitor is started below normal. The price is time: on a full PC the test project took 98, 71 and 73 s
  to build with the compiler server and 140, 120 and 116 s without it. A runner itself goes to normal
  priority while it holds a test machine, and back once it lets it go: it builds nothing then, and
  below normal its small steps waited for a processor with the machine idle. Its own steps were 204 of
  the 615 seconds a live run held its machine on the full PC of 2026-12-28. On 2026-12-29, with the PC
  84 to 93 % busy, they were 62 to 76 in three runs without this and 49 in one with it, which copied
  the add-in as well.
  Two lower settings were measured and left: at idle priority a build that took 28 s at normal took
  396 s, because every other low-priority program goes before it, and Windows' efficiency mode is not
  handed down to the programs a build starts. For the virtual machines nothing works and nothing is
  needed: Windows accepts a lower priority for a machine's two processes and goes on as before, and a
  busy machine took nothing measurable from a normal program beside it (runbook section 4.13).

- ✅ **The live tests ask a search again when it says so, and check the refusal itself.**
  A search waits by itself for a mail that a test just made or moved, and can be refused all the
  same. Where the refusal says that time helps, one shared helper asks again after 20 seconds, four
  times in all, and then fails with the refusal's own words. On the test machine without an index
  every search over a mailbox with mail is refused, and the tests there check that reason. The tests
  that run without Outlook stand on one made-up profile, in which Outlook's mail and the index are
  filled apart from each other.

- ✅ **A test run that passed removes its own build copies, 1.1 GB for a live run, and keeps its results.**
  On 2026-12-25 the maintainer's disk had 15 GB left, and 110 GB of what filled it was what the two
  test runners had left in each checkout: archives of the commit, package feeds, published payloads,
  add-in builds, build trees and crash dumps. Now a run that passed drops everything its commit can
  make again once its verdict stands, and keeps every log, result, screenshot and crash dump. A run
  that failed, or was never tested, keeps everything for whoever looks at it, and the next run in
  any checkout of the repository clears its copies once it ended an hour ago: of the 352 runs that
  did not pass between October and December, 95 in 100 had another run of their checkout after them
  within 51 minutes. Every checkout is cleared because each lives only hours: with a run clearing
  its own alone, those weeks would have left 36 GB, and this way 1 GB. Until now the live runner
  dropped its payloads and build trees after every run, a failed one included, left the add-in
  build, and left everything when it was stopped, which 54 runs were. A run holds a lock file while
  it goes, so no other run takes its files, and holds the lock of an earlier run while it clears
  that one: two runs that started together cleared the same copies until 2026-12-28, and each then
  listed some 250 files the other was deleting as left. A link is never followed, a path over 260
  characters is no obstacle, a build tree that holds uncommitted work, or that somebody locked, is
  left, and a file in use is left and named without changing the verdict. The summary says in one
  line how much was freed. Of several dumps of one crash the first is kept, which holds the process
  as it was at the fault; the reading of each stays. The live runner's build keeps no worker process
  of the build tool alive, because those held a tree's files open past the run. The shared part is
  `Testbed/host/RunCopies.ps1`, and `Testbed/host/Clear-RunCopies.ps1` does the same by hand and
  holds the self-test.

- ⚡ **The build machine runs the suite in two halves at once, with the scripts' self-tests beside them.**
  One after another they used about one of the machine's four processors: many tests wait on a
  server they started, on a clock or on the disk. Of the 230 seconds the suite takes on a quiet PC,
  110 are the tests that drive a server over its own pipe, 197 of 5,772, and the self-tests then add
  71 to 80. On a full PC, on the afternoon of 2026-12-28, the tests and the self-tests took 614
  seconds together where a run of the same tests earlier that afternoon took 1,201, with the same
  results for each test, and the machine's lowest free memory was 2.5 GB where it was 1.9. On a
  quiet PC it has not been measured yet. The halves are one filter and its opposite, so every test
  is in exactly one, each writes its own TRX file, and a half without one fails the run, as does a
  file that does not come back or holds no test. `Tools/Checks/measurement-gate.ps1`, which reads
  the suite's numbers from the log of `dotnet test`, adds those of both halves: one of the two logs
  would have said "0 failed" over a failure in the other. The self-tests run in a second copy of the
  commit, below normal priority, so neither they nor the tests see a file the other made, and
  everything the machine starts has a hidden console of its own. A shared one had failed the first
  whole run: `dotnet test` sets the console it runs in to UTF-8, and the self-test of
  `Set-SignatureSettings.ps1` beside it then put a byte-order mark before its first line to a
  stand-in server, which could not read it. The scripts' server client,
  `Testbed/guest/McpStdioClient.ps1`, and the personal-data check's calls of git send no such mark
  from any console now. The one that measures how busy the machine is waits until the suite has
  ended, and the pass in the other time zone comes last, alone. A run with a filter of its own keeps
  the suite in one piece. The build before them uses the compiler server, which every other build
  goes without so that it gives way to the maintainer's programs: inside the machine nobody else's
  program waits, and without the server 19 of that afternoon's and evening's 20 builds took 153 to
  339 seconds there. The server ends with the build.

- ⚡ **A test run has its NuGet packages ready before it takes a build machine.**
  The build machines' base holds a package feed from before the move to .NET 11, so since 2026-12-15
  every whole run started twice: the first try named the three packages the feed lacks, the PC restored
  and proved every package the revision needs, and the second try ran, with the machine held all along.
  That cost 1 to 2 minutes a run on a quiet PC and 2.5 to 9 on the full one of the night of 2026-12-28.
  Now `Testbed/host/PackageFeedStore.ps1` has them ready before the run queues, staged once for all
  runs, of every checkout, that need the same ones, and the run adds to the machine's feed only what
  that lacks. Which ones a run needs is read from what its commit's project files say about packages,
  frameworks and SDKs, and from the SDK's version, so one set is staged once whatever else changes in
  those files: the first way, their git ids, had staged the same 45 packages 18 times in 15
  hours, 2 to 13 minutes each. Every use checks the SHA-256 of the copy. The
  machine still restores offline and still names a package it misses, after which the run stages its own
  as before. That night a staging took 7 minutes 51 seconds and a copy from the store 2 to 11 seconds.
  New is that a package the feed has only in another version than the commit asks for counts as missing:
  NuGet takes the other version and only warns (NU1603). A live run takes its packages from the same
  store: staging them was 43 to 63 seconds of its build on a quiet PC and 185 that night.

- ⚡ **A finished build-machine run is noticed at once, not up to 15 seconds later.**
  `Testbed/host/Invoke-TestsOnBuildVm.ps1` asked the machine every 15 seconds whether the run was done
  and slept in between, so a finished run held its machine for 7 or 8 seconds more on average. The question now
  waits on the machine, for as long, and is answered the moment the run is done: the same number of
  calls, and no wait after the last.

- ⚡ **A live run builds the suite and proves it once on the test machine, where it did so three times.**
  `Testbed/host/Invoke-LiveTierOnGuest.ps1` ran the whole SDK check twice, each time with an offline
  build of the suite and a list of its tests, and `dotnet test` then built once more before the
  first test. The second check is there for a machine the first one has just installed the SDK on,
  and the checkpoints have carried the SDK since 2026-11-18. By the median of each day it cost 24 to
  52 seconds on quiet days and the third build 30 to 43; on the night of 2026-12-28, with the PC
  full, 101 and 62 to 76. All of it was time in which the run held the machine. Now the check runs
  again only when the first one ran the installer or did not find the SDK on `PATH`, and the suite
  runs with `--no-build`: the folder it runs from was unpacked fresh for this run and built by that
  check. A suite that does not build is refused as before, with the check's own words. That check
  now also runs beside the start of Outlook, below normal priority, where Outlook waited for it
  before: from a frozen checkpoint, and only where the machine has the SDK. The suite starts once
  both are done, and no test sees a difference. The check's throwaway project, which shows that the
  SDK works at all, runs only after the suite did not build or run, to say which of the two is at
  fault: a commit whose suite does not build is told from a machine whose SDK builds nothing. And
  the 47 scripts a machine gets go in one archive, made before the machine is taken, over the
  connection the run has open, where each was a copy of its own.

- ✅ **A live run says how many of its passed tests did their work, and which did not.**
  A whole tier of 2026-12-28 read "203 passed" while 53 of those tests had not run and 6 had found
  nothing to check. A measurement that runs only when it is selected alone, or a check whose subject the
  machine lacks, writes NOT RUN or PROVED NOTHING and passes, and the summary showed none of the 53 and
  one count of the rest. Now the suite's line reads "203 passed (144 did their work, 53 NOT RUN, 6 PROVED
  NOTHING)", and below it each reason stands once with the tests that gave it. `summary.json` has every
  name with its reason. The runner reads this from the output each test left in the TRX file, so a passed
  test that wrote neither line counts as one that did its work. The exit code stays as it was: these tests
  are known and allowed. Reporting them as skipped was looked at and left: xunit 2, which the suite uses,
  cannot skip a test that already runs, and one of the 6 had timed an answer before it found nothing more
  to check.

- ✅ **The live test that closes Outlook prints which question to the index took how long.**
  In two whole runs of 2026-12-26 a search with Outlook closed took 47 and 53 seconds, and
  `outlook_health` just before it 4. In 49 of the 52 runs of that test whose logs are kept, the search
  took a second at most. Outlook was closed and its start held off, so the time went to Windows Search,
  and the logs did not say to which question. The test's service now runs over the product's own index
  client with a clock on it (`TimedIndexClient`), which prints every question of half a second or more
  by its shape, without what stood between quotes, because that is where mailbox names stand. The product's
  client itself chooses what reads the count per folder, so a client around it counts right too: chosen a
  step higher, that count failed under the clock, and every search of these tests was refused. And when
  Outlook does not end, the test names every window Outlook shows, a dialog by its buttons. On
  2026-12-29 it had counted only the main and the mail windows, so its message said that no window was
  there, though Outlook had refused a call for 30 seconds, as it does behind a dialog.

- ✅ **A check fails on a script whose errors Windows PowerShell 5.1 would send to the wrong `catch`.**
  Two typed `catch` clauses beside a general one work under PowerShell 7 and for the first 46 calls
  under Windows PowerShell 5.1, which after that sends an error to the wrong clause. In the clean-up
  of test runs that left a file in use without a word, and only the self-test on the build VM showed
  it (2026-12-28). One clause that names both types was right in 400 of 400 calls.
  `Tools/Checks/check-powershell-51.ps1` now fails on the shape, and no other script had it.

- ✅ **The check for lost mail after a live run tells moved mail from deleted mail.**
  Before and after every live run a guard takes a census of every store the suite must not change.
  It counts every folder, as it always did, and now also walks a folder item by item, up to 5,000
  items per folder and 25,000 per store, which lets it say which items left and tell mail that was
  filed from mail that was deleted. It walks a table of 200 rows per call, so 25,000 items cost
  about 125 calls: the live runs of 2026-12-16 measured each store's census at 179 to 774 ms, in
  stores where it walked 300 items at most, and on 2026-12-21 the root chat decided `QUESTIONS.md`'s
  Q9 on the maintainer's behalf as option (b). A 100,000-item Archive and every folder of the
  160,000-item test corpus are only counted, the census stops walking a store after 120 s and counts
  the rest, and its time limit stays as it is (Q10 (a)). A folder walked before the run is walked
  again after it up to 20,000. A folder whose list did not read, because mail arrived meanwhile or a
  call failed, is read once more before it is only counted (2026-12-28): a folder that is listed
  before the run and counted after it cannot show that one mail went while another came. When a
  folder is only counted, the failure message names the reason, and it says when the reading taken
  after a run was weaker than the one taken before it: then the same untouched mailbox can look like
  a loss on one pass and like ordinary filing on the next. An
  item's received time is read by the zone of the column it came from, because Outlook reports it in
  local time under `ReceivedTime` and in UTC under `urn:schemas:httpmail:datereceived` (Q11,
  measured 2026-10-03); otherwise the same mail got two fingerprints. T1 holds the numbers at their
  edges and both spellings in a zone of the test's own.

- ✅ **The draft tests open a draft themselves only after the product's last call on it.**
  Hunts on 2026-12-16 crashed Outlook in 8 of 8 runs when a draft carried a signature and the test
  opened it a second time, directly, between OutlookAI's calls, each time in the product's own
  `update_draft`; the agent's pattern without that open made 14,519 calls with no crash (runbook
  section 4.15). The suite did the same: `LiveSignatureTests` read its reply's layout through Word
  between the reply, the forward and three updates of that reply, where a suite run crashed Outlook
  on 2026-12-15. Now a check between the product's calls on a draft reads it through the product -
  the stored HTML through the read tool's `include_html`, in
  `LiveDraftChecks.RequireHtmlBodyThroughTheProduct` - and the test's own reads of mail facts, Word's
  layout and form facts wait until the product is done with the draft. `LiveSignatureTests`' reply
  test reads the threading, the reply's Normal style and the forward's layout once, at its end, so
  it no longer reads the reply's layout right after the reply or its Normal style right after the
  swap; Q209 (a) with a signature is held by the forward's layout, and without one by
  `LiveDraftTests`. `LiveHeadlessComposeParityTests` reads the new draft's HTML through the product
  and its form facts after the update, so they are checked on the updated draft.
  `LiveUpdateDiscardTests`' body and inline-image tests read through the product until the last
  update; `LiveDraftTests` and `LiveDraftOptionsTests` make all of a test's derived drafts before
  opening any of them, and read through the product first; the Q149 parity measurement takes its
  stylesheet from a twin the product does not update. Three opens between the product's calls stay,
  each part of what its test measures, none on a window: the inline-image test's write of the old
  linked picture, which no tool can make, and on drafts without a signature the send-hash test's
  reads before its edit and the send-token test's edit between the token and the send. The Q149
  measurements, which never run in a whole-tier run, keep their other reads. The coordinator's
  decision of 2026-12-16 (stream K2, question 8 (b)).

- ♻️ **An Outlook profile is read by one piece of code, and settings by one order of policies.**
  The signatures and the offline periods each walked through the registry keys of a profile, and
  each had its own reader for the text there; one of the two took half a name when the bytes did not
  add up. There is one walk now, told which profile Outlook runs with, and one strict reader. The
  order of the policies stood in five places, and two left Cloud Policy out; it is one small class.
  The rows of the Outlook tab moved from the add-in into OutlookAI.Core, so the tests check the rows
  themselves and not a copy, and check 13, which compared two copies that are now one, is gone.
  Piece D of the decision to keep one copy of code (Q154).

- ♻️ **One class makes every claim that one OutlookAI process at a time may have.**
  Q154, piece C. The registration in the AI apps, the reading of it and the set-up of the .NET
  runtime took `ProcessClaim`; the lock on starting Outlook, the one on the audit log and the one on
  the list of Outlook sessions each made their own mutex, with the same handling of a process that
  died while it held one. All six take the class now. When a claim cannot be made at all, each says
  in its own place what it does, and that is what it did before: Outlook is started without it, and
  the audit log writes its line and marks it. Whether setup or the uninstaller is at work is asked in one place too,
  `InstallerRunning.cs`, and a mutex that exists but may not be opened counts as yes there; the
  add-in took it for no. `check-pinned-constants.ps1` holds its name to `Installer.iss`.

- ♻️ **A project's `.mcp.json` and RegisterAI's answers are read by one JSON grammar.**
  Q154, by the coordinator on 2026-12-15: `McpConfigEditor`, which changes a project's `.mcp.json` in
  place, and checks and walks the file first, carried a strict scanner of its own, and the
  registration in the AI apps (Q246) added `JsonTree`, a reader for
  RegisterAI's documents with the same string, number and literal rules. `JsonTree` now holds the
  grammar once, read into values or only walked, and the editor's validator, its member walk, its
  string reading and its value skip all use it; about 260 lines of the editor's own scanning are
  gone. The validator accepts and refuses what it did but for one shape: white space between tokens
  is still whatever `char.IsWhiteSpace` says and its four refusal sentences are the same, and
  nesting is bounded at 200 objects and arrays inside one another, where the editor's scanner, which
  counted the top object as 0, let an empty 201st through. The walk is now as strict as the
  validator: in a text that is not JSON, with a `\u` escape that lacks four hexadecimal digits for
  one, `McpConfigEditor.TryReadServerCommand` finds no command, where the editor's own walk read
  past the escape. No product path reads such a text, since every caller validates first.
  `T1/McpConfigEditorTests` holds the editor to all of this but the bound, and
  `T1/RegisterAiReadingTests` holds the grammar to the bound and its two entry points.

- ✅ **Every script's self-test asserts through one strict shared set of helpers.**
  Q232 (1), decided on the maintainer's behalf on 2026-11-30. Forty-nine scripts test themselves
  with `-SelfTest`, and each defined its own helpers that say "expected X, got Y": 18 copies of
  `Test-Case` in 7 shapes, 29 of `Check` in 14 and a few more on 2026-12-15. They did not agree on
  what is equal. Some took `$null` for an empty string, most took a one-item array for its item, and
  every one that compared text used `-ceq`, which compares as a language does: it took `ab` with a
  soft hyphen in it for `ab` under both shells, and with a zero-width space in it under PowerShell 7
  alone. `Testbed/guest/ScriptHelpers.ps1` now has one set: `Start-SelfTest`,
  `Assert-SelfTestEqual`, `Assert-SelfTestTrue`, `Assert-SelfTestThrows` and `Complete-SelfTest`.
  Two values are the same when both are `$null`, both are arrays whose items are the same one by
  one, or both are scalars whose texts match character for character, so `3` and `'3'` still agree.
  A dictionary, a list that is no array or an XML node is not compared, since its text does not show
  what it holds. A condition must be a `[bool]`, and a self-test that ran no assertion fails.
  `Tools/Install-GitHooks.ps1`'s self-test pins each of these rules. All forty-nine use the set.
  Forty-seven were converted in commits of their own, in two batches: first the six in `Tools/` and
  the add-in installer, the seven `Measure-*.ps1` and the sixth guard, `check-wmi-queries.ps1`; then
  the rest of the guest scripts and the sixteen in `Testbed/host/`. The six that travel to a machine
  by themselves - `Set-GuestClockHold.ps1`, `Set-OutlookCrashDumps.ps1`,
  `Watch-OutlookFirstChance.ps1`, `Start-OutlookUnelevated.ps1`, `Install-MailSink.ps1` and
  `Invoke-BuildVmRun.ps1`, which the build-VM runner copies into the VM alone and which says so
  now - load the shared file inside their self-test alone, which runs only in a whole checkout, where
  they carried 608 lines of copies at first; the guards they use on the test machine stay copies
  that check 4 holds identical, and it refuses a shared function called outside the self-test
  without one. The refusal checks of `Switch-AddInBuild.ps1`, `Install-MailSink.ps1` and
  `Get-ExchangeCredential.ps1` went to `Assert-SelfTestThrows`, the last one's wildcard patterns
  becoming the text a refusal must contain, case and all; `New-LiveTestSettings.ps1`'s own rule for
  a refusal message asserts through `Assert-SelfTestTrue`. `Restart-Guest.ps1`'s and
  `Set-GuestClockFrozen.ps1`'s `Check` took the actual value first, and the first compared ignoring
  case; their calls now put the expected value first. 198 of the scripts' cases had passed only
  because the old helpers compared loosely, and now compare with the value the code returns: 134
  arrays had been compared with their items joined into one text, and 64 results that are nothing
  with `'<null>'` or an empty string. Thirteen scripts loaded the shared file after their self-test
  had run, or never; they load it first now, `check-personal-data.ps1` inside its self-test alone,
  since the git hooks run a copy of it by itself. Every converted self-test counts as many
  assertions as before, but `Install-GitHooks.ps1`'s, which counts its 27 pins too. The last two
  followed on 2026-12-28: `Set-OutlookIndexingDisabled.ps1`'s, which had a `Pass` and `Fail` of its
  own, and `measurement-gate.ps1`'s, which collected problems and made no assertions.

- 📝 **The mail server's README says that a folder with `/` in its name is addressed by its ID.**
  `McpServer/README.md` fact 17 said a folder whose name holds `/` could not be named in a `folder`
  argument, and listed a store's name in a display path and an attachment's file name as not
  measured. Since Q131-Q136 every folder is named by its ID, and both were measured in October
  (runbook section 8 items 27 and 29); the fact says so now, and names a delegate's and a delegate
  folder's name as still unmeasured. Runbook items 29 and 30 record the runs, on master's code, of
  the attachment test and of the edge-name cases carried over on 2026-12-15, and items 26, 28 and 30
  say where the October raw output went when its worktree was retired.

- ✅ **New test VMs and clones are made in the testbed's own folder, never the host's default folders.**
  On 2026-11-30 all ten test VMs were moved with Hyper-V's `Move-VMStorage` into one folder per VM in
  the testbed's project folder, and the host's default folders were pointed at a folder kept empty on
  purpose, so that a VM made without explicit paths stands out. `Testbed/host/New-TestbedVm.ps1` put a
  new VM in the host's default folders and its disk in the host's default disk folder, and
  `Testbed/host/New-TestbedClone.ps1` put a clone and its export there too. A new VM now goes in a
  folder of its own in the project folder, which the script reads from the testbed VMs that exist
  (`-ProjectPath` when there are none): `New-VM -Path` makes its configuration folder, its disk goes in
  its `Virtual Hard Disks` folder, its checkpoints and smart paging in the folder itself, and its spec
  beside them. A clone goes in a folder of its own beside its source's, and the export is staged in the
  project folder's `_exports`. Neither script asks the host for its default folders any more, which both
  self-tests pin. `Testbed/testbed.json` names the Exchange VM's disk where it is now, and runbook
  section 4.16 records the move and what was checked after it.

- ♻️ **Five test-machine scripts look at windows through the product's own code.**
  `Set-OutlookProgrammaticAccess.ps1`'s prompt watch, `Measure-TrustRemoval.ps1`,
  `Measure-PinWindows.ps1`, `Start-OutlookUnelevated.ps1`'s starter and `Restart-Guest.ps1`'s quit
  script each declared four to six of the window calls Core declares - EnumWindows,
  GetWindowThreadProcessId, GetClassName, IsWindowVisible, IsWindow, IsIconic and GetWindowRect - in
  C# of their own: 26 declarations, with five copies of the callback and two of the window
  rectangle, P10 in the code-sharing survey. Core, the add-in and the tests have declared those
  calls once, in `NativeWindows`, since the refactor's stage S4. Each script now compiles
  `McpServer/OutlookAI.Core/AddIn/NativeWindows.cs` after its own C# in one Add-Type, as the release
  script compiles `InstallerSignature.cs`, and keeps only the calls nobody else makes. The quit
  script's read of Outlook's elevation from its token, which sat beside its window calls, is the
  scripts' shared `Get-ProcessElevation` now, defined on the guest from its text in the quit
  script's preamble. The file is C# 5 with its usings inside its namespace, so it
  compiles after a script's own source in Windows PowerShell 5.1; its one part that is not, the way
  from an Outlook window object to its window, moved to `NativeWindows.OleWindow.cs`, which only
  Core compiles. A script reads the file beside itself on a guest, or from the checkout it runs in,
  through `Get-NativeWindowsSource` in `Testbed/guest/ScriptHelpers.ps1`. The live runner, the
  trust-removal probe's runner and step 4a of `Testbed/README.md` stage it with the guest scripts,
  and `Restart-Guest.ps1` sends it to the guest inside the quit script. Invariant 16 of
  `check-pinned-constants.ps1` fails when a script under `Testbed/` declares EnumWindows again, when
  fewer than five compile the file, or when a route to a guest leaves it out. As the maintainer
  decided on 2026-11-18 (Q171 (c)).

- 📦 **The add-in's two builds share one set of guards, so each does what only one of them did.**
  `Testbed/host/Publish-AddInPayload.ps1`, which builds every release and the test machines' add-in,
  and `Tools/Switch-AddInBuild.ps1`, which builds a dev build for the maintainer's own Outlook, are
  the two scripts that may build the add-in (Q81), and each restated the build's three guards and the
  helpers around them: 21 functions, 6 of them alike and 15 drifted apart. They are one copy now, in
  `Testbed/host/AddInBuild.ps1`, with the values the guards rest on, and
  `Tools/Checks/check-powershell-51.ps1` check 4 holds them to it (Q154). Where the copies had
  drifted, each build now does what only one did. The release's build pins Visual Studio's
  registering behaviour off (`BuildingInsideVisualStudio=false`), as the dev build always had, so
  a value in the environment cannot let `OutlookAI.csproj` register a build. And the dev build's
  comparison of its stand-ins with Visual Studio's own VSTO targets (`-CompareInstalledTargets`, D7
  (c)) also checks that the targets still call each writing task and still put
  `RegisterOfficeAddin` and `VisualStudioForApplicationsBuild` on PrepareForRun, as the release's
  did: eight checks where it made three. Each script keeps its own stand-ins' sentinel, throwaway
  certificate and messages, and the dev build's self-test feeds the comparison the release's
  synthetic targets.

- ✅ **The values that test-machine scripts copy from the C# code are checked against it.**
  Five guest scripts spell out values the C# holds, because they run on the test guests with no
  assembly of this repository loaded. `Install-MailSink.ps1` writes the live tier's subject tag
  `[OutlookAI-McpTest]`, `Measure-SignatureDialog.ps1` and `Measure-SignatureRoaming.ps1` the test
  signatures' prefix `OutlookAI-McpTest-`, `Add-IdentityAccount.ps1` the POP3 account class, and
  `ScriptHelpers.ps1`'s `Test-IsMailAccountEntry` the MAPI service class with the five data-file and
  address-book service names. Nothing compared them. The new T1 `ScriptConstantCopyTests` reads
  each declaration and holds it to `LiveOutlookTestMailer.SubjectTag`,
  `SignatureCatalog.TestSignaturePrefix` and `ProfileAccountEntries`' classes and service names, and
  changes no script: Q171's checked copies, settled for these on 2026-11-20.
  `Connect-ExchangeAccount.ps1`'s `AccountType -eq 0` is not among them, because no C# here reads an
  account's type, so it copies nothing.

- ♻️ **The mail server and a test-machine script share one copy of their Windows file calls.**
  `Testbed/host/New-LiveTestSettings.ps1` makes sure the file it writes does not really land in a
  `live-fixtures` folder: it opens the folder for no access, asks Windows for its final path and
  counts a file's hard links. It declared those calls in C# of its own, and took the `\\?\` prefix
  off the final path again in PowerShell. Core makes the same calls in three places: the attachment
  writer's folder check, which reads a folder's final path and strips the prefix the same way, the
  audit log's identity of its file, which reads the same file information, and `Kernel32`'s
  `CreateFileW`. They are one public C# 5 file now, `McpServer/OutlookAI.Core/Interop/Win32File.cs`:
  the open, the final path with its prefix strip, the file information and `CreateFileW`, each
  loading kernel32.dll from System32 only. Core's three use it, and the script compiles it in the
  same Add-Type as its probe class, which keeps only the 8.3 short name Core has no use for. As the
  maintainer decided on 2026-11-18 (Q171 (c)). The add-in reaches none of it, since it names nothing
  of Core outside `OutlookAI.Core.AddIn` (check-pinned-constants.ps1, check 15).

- ♻️ **A release checks the installer's signature with the updater's own code.**
  Before an installed copy's updater runs an installer it has downloaded, WinVerifyTrust has to
  answer 0 or CERT_E_UNTRUSTEDROOT - the answer a valid signature by the self-signed release
  certificate gets - and the signer has to be the pinned certificate. `Tools/Publish-Release.ps1`
  makes the same check of the installer it has just signed, and did so with a C# copy of the call
  and the rule restated in PowerShell; its copy lacked the updater's fail-closed answer for a call
  that throws. The check is now `InstallerSignature`, in OutlookAI.Core's add-in part: the add-in
  calls it, and the release script compiles the same file with Add-Type, as the maintainer decided
  on 2026-11-18 (Q171 (c)). The file is therefore C# 5, the language Windows PowerShell 5.1's
  Add-Type compiles, and names nothing else of Core. Its call loads wintrust.dll from System32 only,
  which Core and the add-in already required of every call they make and nothing required of what
  Add-Type compiles. A refusal names what the update line would show, as in "every installed copy
  would refuse this installer: Installer was not signed by the expected OutlookAI certificate."
  Nothing outside Outlook ran the updater's check before; the new T1 `InstallerSignatureTests` pin
  the rule against WinVerifyTrust answers written out by hand, and run the call on a file with no
  signature, a missing file and the .NET runtime's own core library, which Microsoft signs.

- ♻️ **Bytes are written as hex and read back in one place, and no id or hash changes case.**
  The code-sharing refactor's hex stage (Q154). Nine writers of bytes as hexadecimal, six of a
  SHA-256, two of a number and three readers each had their own copy - in the entry and store ids,
  the index search's rows, the special and archive folders, the profile's sections, the COM
  session's tables and properties, the send confirmation, the update_draft intents, the page tokens,
  the audit log, a signature's RTF pictures and the private runtime's download check - and they all
  use Core's `Hex` now, as do the server's and the corpus tool's calls of .NET's own writer. Each
  caller names the case it writes, the one it wrote before: uppercase for every id, as Outlook
  writes an entry id, and lowercase for the hashes and tokens that were. Five of those outputs were
  pinned first, to values computed outside OutlookAI, and held before the fold and after it: the
  send confirmation's hash, the update_draft intent key, a page token, the audit log's writer mutex
  and the picture SHA-256 list_signatures reports. The reader of a conversation index, which .NET's
  hex number parsing let take a space inside a byte, refuses one now, as the store id's reader did:
  all three of its sources are Outlook's own `ConversationIndex` property, which Outlook writes as
  two digits a byte with nothing between them. Three checks of hexadecimal digits that stage S6 had
  missed - in a profile section's registry key and the audit log's reading of a CRC - use `Hex` too,
  and the COM session reads a binary value that comes as an array of single bytes in one place,
  where it had two copies. What stays is .NET's own formatting and parsing of a number in a message
  or an escape, such as an HRESULT, a character's code or a store hash's digits.

- ♻️ **The mail server keeps one copy of what it had written two to five times over.**
  The code-sharing refactor's stage S6 (Q154) folds the server's own repetition that the survey of
  2026-11-17 found, its groups S01 to S14. The index search renders its dates with the sweep's
  `DaslDateLiteral`, the same format and the same rule for a local time. Hexadecimal digits are
  checked in one place, `Hex`, in the add-in's part of OutlookAI.Core; the five copies differed in
  what they made of an empty string, and each caller now says. A failed COM call is described by
  `ComObjects.DescribeFailure`, where nine catch blocks of the COM session and the mail service each
  wrote out its text, and they say what they said before. Everything that lives under
  `%LOCALAPPDATA%\OutlookAI` - the audit log, the session registry, Outlook's start log, attachment
  downloads, signature backups, the add-in's temporary HTML and the private .NET runtime - finds
  that folder through `SharedState.Root`, where six places built it; the check that no test names
  the real audit log watches that name too. The COM session opens an item by its EntryID in one
  place, `OpenItem`, where 21 work items wrote out the two calls; checks a mail item through
  `OpenMailItem`; and reads where a moved item is through `ReadMoveOrigin`, for both moves.
  move_mail and archive_mail walk their batch through one `MoveBatch`, and the index store map
  decides a store found by name and one found by identity through one `DecideStoreMatch`. The corpus
  tool's PNG writer takes its CRC-32 from the audit log's `AuditCrc32` and its designated Calendar,
  Contacts and Tasks from the product's `SpecialFolders.OpenDesignated`, where it kept copies of
  both; its build and re-index write one manifest header, its two populations one conversation
  message, and its date and placement probes pick their rung through one `CorpusProbeLadder`. The
  draft tools' descriptions that two or three tools wrote out word for word are constants, and the
  writing rules each tool checked before its call are one `WritingDraftAsync`. The two draft results
  declare their 27 common fields once, in `DraftOutcomeBase`, and new_draft's and update_draft's
  answers keep their key order, which differs between the two: the tool layer's JSON settings give
  each result its own through a contract modifier, `DraftResultKeyOrder` (question 233 (c); T1
  `DraftOutcomeOrderTests` writes both with those settings). Left as they are: the draft tools'
  parameter lists, because the MCP SDK reads each tool's parameters from its own method.
  The COM host's supervisor, which declared the
  same six parameters for its gated call and for its call past the gates, has one `InvokeAsync`
  since S13; its own warm-up and liveness probe call it with `throughGates: false`. The corpus
  tool's thirteen operations, which each opened Outlook, its namespace and its stores and released
  them the same way, do it through one `WithOutlook` since S5b, the twelve that work in one store
  through `WithCorpusStore` on it. The product's session, the live tests' mailer, the compose drafts
  and the corpus tool start Outlook and find a store by its name through one `OutlookAutomation`,
  and the mailer and the corpus tool release a COM object through Core's `ComObjects.Release`, where
  each kept a copy. Since S6, Core declares each Win32 call once: the audit log's opening of its
  file and the attachment writer's of a folder or a file were one declaration written twice, as were
  the session registry's and the start observer's closing of a handle, and the audit log declared
  the current process's id beside the one the add-in's window calls declare. The kinds of store
  Outlook names - the user's own mailbox, another person's, public folders, a data file - were bare
  numbers in nine files and constants in six more: they are one table, `StoreTypes`. How many a list
  of Outlook's holds, where Outlook may refuse to say, is read by one `ComObjects.TryCount`.

- ♻️ **The live tests end and restart Outlook through one shared helper.**
  The compose measurement's stop in `LiveComposeProbe`, whose `Application.Quit()` from a client
  holding nothing else was private there, and the quit protocol `LiveDisconnectRecoveryTests`
  carries are folded into `T2/LiveOutlookRestart.cs`, so AGENTS.md's rule 7 for Outlook is kept in
  one place. The Inspector and Outbox counts come first, and an Outlook that ends by itself while
  they are read ends the stop: in the Q149 smoke on 2026-11-18 a cell's stop met the Outlook the
  cell before had just let go of, and the product's start guard reported it as an Outlook that
  exited while it started. An Outlook that ends by itself while the stop first waits for it gets the
  same five seconds before the next start as one a rung ended, where it used to get none: in that
  smoke a start less than a second after such an exit was followed by a crash in
  `mso40uiwin32client.dll`, though whether the one caused the other is not known. A step the stop
  and the compose measurement bound in time throws its own failure, as a direct call would.
  `Task.Wait` handed it on inside an `AggregateException`, which no catch around such a step looks
  for, so the stop's catches never matched, and a compose that threw failed the whole Q149 test
  instead of being recorded as its cell's result. A person's windows are closed only after three
  minutes without input. The rungs go in order: WM_CLOSE to Outlook's windows, its hidden Explorers
  closed, then `Application.Quit()`, and Outlook is never killed. One rung is new, for a window-less
  Outlook that a client still holds, which `Application.Quit()` would only park: one Explorer shown
  through the product's goto surface and closed the way a user closes it, as the disconnect test
  ends Outlook. It counts only this Windows session's Outlook, by the product's own rule. A start
  opens Outlook with its window through the shell, as the guest runner does, so the Outlook inherits
  no handle of the test host: one the test host started itself held a live run's output pipe open
  for 50 minutes after its suite had finished (Exchange VM, 2026-11-18). The measurement stops and
  starts Outlook through it. The disconnect test keeps its own scenario, which is what it tests, and
  takes from it its window probe, its Outbox refusal, its user-protection meanings and its one test
  for a session that died under a call, the `ObjectDisposedException` it met on the Exchange test
  machine among them (runbook section 4.4a, run 8). `T1/LiveOutlookRestartTests` pins the order of
  the rungs, that test for a dead session, that a bounded step throws its own failure and not a
  wrapper, that an Outlook that ended by itself is settled before the stop returns, and that nothing
  in it kills Outlook.

- ✅ **The testbed can build an installer that carries the mail server, to test the installed product.**
  `Testbed/host/Publish-AddInPayload.ps1 -WithServer` publishes the mail server and
  `OutlookAI.RuntimeSetup` into a testbed build's installer, as a release does, signed with the
  throwaway certificate and versioned 99.99.99.0 like every testbed build. It proved the private
  .NET 11 runtime on `OutlookAI-Unindexed2` (Q172, runbook section 4.12): a fresh install and a
  silent update from v3.1.0.325, each run as the logged-on user without administrator rights, left
  the runtime in place, the server answering `initialize` and `tools/list` on it, and the COM host
  starting on it through `DOTNET_ROOT`, which without that variable refused to start there.

- ⬆️ **The mail server, its tests and its tools build for .NET 11, and the add-in as C# 15.**
  The maintainer moved OutlookAI to .NET 11 on 2026-11-18 (Q172). Every project under `McpServer/`
  targets `net11.0-windows`, `OutlookAI.Core` and the audit-log stress writer keep their `net48`
  target beside it, and the security analysers run at `11.0-all`, whose 94 rules are the ones
  `10.0-all` ran, so the build found nothing new. System.Data.OleDb, Microsoft.Extensions.Hosting
  and System.Drawing.Common move from 10.0.10 to 11.0.0 with it - OleDb's 11.0.0 still carries the
  .NET Framework asset Core's `net48` build uses - and `Tools/Test-VulnerablePackages.ps1` finds no
  known vulnerability in any package of the seven projects. The VSTO add-in stays on .NET Framework
  4.8, because a VSTO add-in cannot run on modern .NET, and compiles as C# 15 instead of the C# 7.3
  a .NET Framework project gets by default; `Properties/LanguageFeatureStandIns.cs` declares, as
  source, the few types records, init accessors, required members and argument-expression guards
  look up by name, and a feature that needs the modern runtime the compiler refuses there. What a
  user sees of it is the runtime setup now brings for the mail server. One thing works otherwise
  under .NET 11: a thread that holds Outlook's objects no longer serves calls to them while it waits
  in `Thread.Join`, which made a live test's clean-up wait three minutes for work that was done
  (2026-12-29). The tests now wait for an event there; the mail server has no such wait.

- ✅ **A compose test names each window it finds on screen, at its start and in its failure.**
  `LiveHeadlessComposeParityTests` failed twice on 2026-11-18 with "user-visible windows 1 -> 3" and
  nothing else: it counted the windows, so nobody could say what the two new ones were. And some runs
  found the two already showing when the tests began, counted 3 -> 3 and passed. Both of its tests
  now list the counted windows in their output as they start, and again after composing, through
  `ComposeSurface.UserVisibleWindowHandles`, a read-only list made with the count's own filter; when
  the count goes up, the failure names them too, as does the first test's check that a window-less
  Outlook starts with none. Each window is given by its class (`rctrl_renwnd32` is Outlook's own, a
  compose window among them), its title with everything but the window's kind reduced to the test
  tag and a hash, its process, its rectangle, whether it is cloaked or minimised, when it was read,
  and whether it is new. The count and the list are set side by side, so a drift between their
  filters shows. What the tests assert is unchanged.

- ✅ **The test machines carry the .NET 11 SDK beside .NET 10.**
  OutlookAI moved to .NET 11 (Q172), and nothing on .NET 11 could be tested until the test machines
  had its SDK. Each of the three build machines has a new base checkpoint,
  `CP-04-SDK11-TEST-READY-UTC`, which the build runner now restores: SDK 11.0.100 and, beside it,
  .NET 10's SDK 10.0.404, both staged as media and held to the SHA-512 in Microsoft's release
  metadata. SDK 10.0.404 is there because a branch still on .NET 10 is built by the newest SDK on
  the machine, and SDK 11 builds .NET 10 against the 10.0.15 targeting packs, which a machine with
  no network has only from that SDK; it replaced 10.0.401 in place. Each build machine made its own
  checkpoint by the same steps, one at a time, each under the runner's lock and a lease. The
  Exchange test machine has both SDKs too, in a new checkpoint, `CP-10-SDK11`, made on the one with
  Office re-armed. The two Outlook test machines have new frozen-clock checkpoints with SDK 11
  beside 10.0.401 (10.0.404's install took 7 minutes, more than the indexed machine's clock margin
  allows); the live runner restores them since the code moved to .NET 11, because there a .NET 10
  branch would lack those packs, and the clones of those two machines are new copies of them,
  `OutlookAI-Indexed3` and `OutlookAI-Unindexed3`. The states of before .NET 11 were deleted on
  2026-12-28, once no branch in use named them (question 279 (a)): the clones `OutlookAI-Indexed2`
  and `OutlookAI-Unindexed2`, `CP-03-SDK-TEST-READY-UTC` on the three build machines, and
  `CP-22C-FROZEN-CLOCK` and `CP-16B-FROZEN-CLOCK` on the two Outlook machines. They held about
  104 GB. The two documents from which a machine is rebuilt, `Docs/live-tier-on-the-vm.md` and
  `Testbed/README.md`, were read against the machines and the code the same day: every command uses
  the numbers of `Testbed/testbed.json`, a machine built from nothing gets the .NET 11 SDK alone,
  `Testbed/MEDIA.md` says what an Office past its 30 days still does (it reads, and creates no
  item), and the lists of open questions hold only what is open. `Install-DotnetSdk.ps1`
  installs SDK 11 by default, builds its probe for the major it is asked about and pins that SDK
  there, and installs without verifying for a frozen machine, where every second before the
  checkpoint moves its clock. The live runner names the SDK each machine's install step must find,
  and a relative output folder no longer breaks the live-tier payload's offline feed check. The test
  machines' own copy of the mail server carries its runtime beside it, so
  `McpServer/Directory.Build.props` gives the server the installed product's search for a runtime,
  the private one and then the machine-wide one, only when it is not published that way: with it the
  copy took the machine-wide .NET and exited at once ("The library 'hostpolicy.dll' required to
  execute the application was not found"), and from 2026-11-18 to 2026-11-20 four guest scripts
  could not start it. A search property on the publish's command line does not do, measured on
  2026-11-20: it reaches the COM host's project too, and the publish then leaves
  `OutlookAI.ComHost.exe` out. `Tools/Checks/check-pinned-constants.ps1` holds the condition and
  refuses either property on a script's command line. The installed product was never affected.

- 📝 **The two measurements of drafts with nothing shown are in the repository, with their mistake.**
  `Docs/research/q223-word-unseen` is the one the maintainer chose from on 2026-12-28: every way that
  was tried to have Outlook's Word editor with no window seen, on Office LTSC 2024 and 2021, with the
  results of each run. The way he chose, Outlook's "Message" page, turned out that same day to make
  mails leave as `winmail.dat` when it stays in the draft; both files say how the runs missed it.
  `Docs/research/q223-drafts-without-the-editor` is the other: drafts written as OutlookAI's own HTML,
  or in a Word of OutlookAI's own, neither of which was built. `Testbed/MEDIA.md` names the Office LTSC
  2021 medium they were measured with.

- 📝 **The README explains the hidden window that keeps Outlook running, and when it closes.**
  It was written before pins existed. It now says that the first draft written in an Outlook with no
  window adds one hidden window, which every agent session shares and connecting never adds; that
  the last session to end closes it, whichever made it, and Outlook then ends at once; that your
  exit, by File > Exit or by closing the last window you opened, makes the sessions close it; and
  that a session whose process was killed leaves its hidden window to the others or to the next
  session, with File > Exit ending Outlook meanwhile and `outlook_health` naming it. The 10-12
  minute exit is now given as what it was: one measurement, on Office LTSC 2021, before pins. The
  old claim that Exit Now on the tray icon disconnects and exits at once is gone. And where it said
  every draft is written in a compose window nobody sees, it now says what Q149 measured on Office
  LTSC 2024 and what changed with it: with no Outlook window open, the first draft after each start
  of Outlook shows its compose window near the top left of the screen for 80 to 650 ms, which on the
  test machines took neither the foreground nor a key from a person typing in another program, and
  no later draft shows anything. Since 2026-12-15 it adds that where Windows' default foreground
  lock of 200 s is in effect, the window took the foreground once in 12 such drafts made after more
  than 200 s without input (Q223 (b)).

- ♻️ **The scripts share one copy of the helpers they restated, in Testbed/guest/ScriptHelpers.ps1.**
  Seventeen scripts each declared the same `Invoke-NativeCommand`, the wrapper every program call
  goes through so that Windows PowerShell 5.1 cannot end a script on the first line a program writes
  to stderr. All seventeen now dot-source it from `Testbed/guest/ScriptHelpers.ps1`, where decisions
  Q166 (b) and 215 (a) put the helpers the scripts share, so that every route that carries the guest
  scripts to a test machine carries the file too. It is a dot-sourced file and not a module because
  a module does not pass the caller's error settings through: measured 2026-11-18, a script running
  a program through the wrapper from a module died on that first stderr line under Windows
  PowerShell 5.1, and came back with the program's exit code when the same function was dot-sourced.
  `Tools/Checks/check-powershell-51.ps1` now follows dot-sourced files, so a call through the shared
  wrapper counts as one through a copy always did, and its new check 4 fails a copy of a shared
  helper anywhere but in a script marked `# travels-alone:`, and there a copy that differs from the
  shared one. Six cases that break those rules were run against it here, and it failed each.
  `Testbed/README.md` names the file, and its step 4a stages it with the other guest scripts. The
  build and release scripts' own helpers went the same way: the run of a program into log files
  under a deadline (`Invoke-Logged`, five copies), the tail of such a log (`Show-LogTail`, four),
  the quoting of one argument (`Format-Argument`, two) and the elevation test (`Test-IsElevated`,
  two). The build-VM runner, which reaches the VM on its own, keeps its own run of a program, which
  quotes its arguments and stops the whole process tree, as `Invoke-LoggedStep`. And three `Tools/`
  scripts that restated the import of the running edition's own Security and Utility modules now
  dot-source `Testbed/host/OwnEditionModules.ps1`, as the host scripts do. The progress line `Say`
  had 27 copies in 12 bodies: the 18 that print the time and the message, and append the line to the
  script's log where it keeps one, are one function now, in the shared file, and the SDK installer,
  which reaches a fresh machine on its own, keeps an identical copy the check holds to it. Five
  scripts that collect their lines into a report and print them without the time now share
  `Write-ReportLine`. The mail sink's installer, whose log starts only once its guards have passed,
  calls its own `Write-SinkLog`, and the build-VM runner, which reaches the VM on its own and
  appends to its log in a way the host can read while it grows, its own `Write-RunLog`. `Say`
  appends only to the log of the script that calls it, read as `$script:LogPath`: it used to take
  `$LogPath` from whichever script up the chain had one, so `Publish-LiveTierPayload.ps1`, which
  keeps no log, wrote its progress into the live runner's run.log as well, which a live run showed
  on 2026-11-18. The live tier's runner and the trust-removal probe, the last two runners with
  copies, dot-source the file too, for their program calls, `Say` and `Stop-Refused`, and share with
  the build-VM runner `Format-Seconds`, which in the live runner had shown 59.6 s as "60 s", the run
  directory's name (`New-RunId`, which takes the guest's kind or the probe's scenario as a label),
  the TRX reader (`ConvertFrom-TrxText`), the lease decision (`Get-LeaseDecision`, now handed the
  run's whole lease reason) and the exit code of a task on a guest (`Get-TaskExit`, whose line the
  probe now writes as the live runner does). The clone maker's `Stop-Refused` went the same way.
  What the live runner and the probe each wrote out about a guest - its Hyper-V id, its state, the
  wait for its heartbeat and the restore of a checkpoint over it - is `Get-TestbedVmId`,
  `Get-TestbedVmState`, `Wait-TestbedHeartbeat` and `Restore-TestbedCheckpoint` in
  `Testbed/host/TestbedPool.ps1`, beside the narrow queries they ask, and the build-VM runner waits
  for its heartbeat through the same function. So the probe now saves a running guest before it
  restores a checkpoint over it, as the live runner has since 2026-11-18, and asks for a heartbeat
  with one narrow query where it asked 23 WMI operations. `Restart-Guest.ps1` looks for a running
  setup of OutlookAI under the one name setup claims, and no longer under a second that no setup ever
  had. `Restart-Guest.ps1` and
  `Set-GuestClockFrozen.ps1`, which print what a heartbeat reads, share `Get-VmHeartbeatStatus`.
  Check 4 now holds the host's pool and lease files, `TestbedPool.ps1` and `TestbedLeasePath.ps1`,
  to one copy as well. The guest guard went the same way: whether a session is a test guest's - its
  account and the prefix of its computer name - and the refusal a script throws on any other machine
  are `Test-GuestIdentity` and `Assert-TestbedGuestIdentity` in the shared file, which each script
  hands its own words for what it would have done there. Five guest scripts call them from the file;
  five that reach a machine on their own - the first-logon script, the SDK and mail sink installers,
  the crash-dump arming and the unelevated Outlook start - keep copies check 4 holds identical.
  Where a guard took an empty prefix to match every computer name, the shared one refuses it, and
  the Exchange VM's three measurements and the Outlook start now refuse in the same words as the
  rest. `check-testbed-references` check 9 accepts the shared guard only after the script
  dot-sources the file, and fails a shared guard that stops reading the account or stops throwing;
  both failures were made on a scratch copy, and it reported each. The Outlook profile scripts'
  helpers went the same way: the key Outlook keeps its profiles under, the profiles there, the
  profile a .prf names and whether a profile entry is a mail account were restated in
  `New-OutlookProfile.ps1`, `Set-DefaultOutlookProfile.ps1`, `New-TierProfile.ps1` and
  `Build-Corpus.ps1`, two to four copies each, and are one copy in the shared file now.
  `Build-Corpus.ps1`'s `Write-Preflight` and `Reset-HubPopulation.ps1`'s `Write-Line`, one
  three-line function under two names, are the shared `Write-LogLine`. And check 4 now reads a
  function defined inside another one, as a self-test's helpers are, as well as one at the top of a
  script: a scratch copy that hid a copy of a shared helper inside a self-test failed it. The other
  guest guards went the same way: whether the session is elevated, whether PowerShell is 64-bit and
  whether Outlook is running are `Assert-Elevated`, `Assert-Bitness` and `Assert-OutlookNotRunning`
  in the shared file, each refusing in one form with the words its script hands it, in place of ten
  copies in six files, two of them named `Assert-OutlookClosed` and one written inline. The profile
  writers' reason is said once, in `OutlookMapiInterop.ps1`, and the SDK and mail sink installers
  keep copies check 4 holds identical. What `-Verify` does about ImportPRF
  (`Resolve-ImportPrfClearance`, two copies) is one copy too, and so is the one helper of the
  self-tests with a single form, `ConvertTo-SelfTestText`, which four of them compared values by. The
  profile scripts no longer look for an Office version, because every supported Outlook uses 16.0.
  The measurements' short hash went
  the same way: the two scripts on the Exchange machine that print a value they may not show as a
  SHA-256 prefix each had their own `Get-ShortHash`, one of 12 digits that ignores case and one of 8
  that keeps it, and both call the shared one now, each saying which it needs, so every hash they
  print is the one they printed before. The second's hash call is proven by its self-test alone,
  which pins the exact digits: that script runs only on the Exchange machine. The attach to a
  running Outlook went the same way. Four scripts attached each their own way -
  `Reset-HubPopulation.ps1` through the Running Object Table and then the class factory,
  `OutlookDialogUia.ps1`'s dialog helper through the class factory once it had seen Outlook run in
  its session, and `Measure-FolderIdResolution.ps1` and `Measure-SignatureRoaming.ps1` through the
  table alone, which an Outlook that has not yet lost the focus is not in: the first could not
  attach on a test machine where Outlook had just started. All four use `Connect-RunningOutlook`
  now, and since 2026-12-28 so do the last three that asked the table alone:
  `Measure-ExchangeIndexIds.ps1`, `Measure-OfflineWindow.ps1`, and the `-Verify -WithOutlook` of the
  add-in's installer, which every live run of a commit's own add-in now runs. That attach asks the
  table first and the class factory only once an OUTLOOK.EXE runs in the caller's own session, so it
  never starts one, and says which way it went. `check-testbed-references` check 9 takes a call of
  it for an opened session, so a guest script that only attaches and reads still has to pass the
  guest guard first. The two readers of a comma list became `Split-CommaList`. The MCP server's
  stdio client is one copy too:
  `Invoke-GuestMeasure.ps1`, kept as found until then, and `Measure-PinWindows.ps1`, whose sessions
  were a C# class of its own, both use `Testbed/guest/McpStdioClient.ps1`. It took on what the
  second did that it did not: a read still waiting when a reply's time runs out is kept for the next
  one, where the next read used to throw; a server starts without the initialize for a caller that
  times it; a request goes out now and its reply is read later; a silence can give back nothing
  instead of throwing; a reply must carry a result or an error; and the end of the server's standard
  error is waited for. A server that cannot be initialized is stopped, and the error says what it
  wrote. `Set-SignatureSettings.ps1`'s self-test now talks to a stand-in server through it as well
  as checking its pure parts. The read of whether another process's token is elevated, 1 or 0, or -1
  when it cannot be read, was a class of its own in four scripts, five times, and is
  `Get-ProcessElevation` in the shared file now. `Register-InteractiveTask.ps1` dot-sources the
  file, which the trust-removal probe stages beside it; the add-in installer's first-run job and
  `Restart-Guest.ps1`'s read of a guest's state run where the file's functions are not, and are
  handed its text; and the unelevated Outlook start, which travels alone, keeps a copy check 4 holds
  identical. `Restart-Guest.ps1`'s quit script kept its own, inside the class that holds its window
  calls, until those calls became Core's: it is handed the function's text too, in the preamble it
  runs after. The add-in's VSTO trust and payload helpers went the same way: the guest's installer,
  `Tools/Switch-AddInBuild.ps1` and `Testbed/host/Publish-AddInPayload.ps1` each restated how the
  VSTO runtime keys and compares a trust entry, the key a signed manifest carries, how two keys
  compare, the trust entries, Outlook's hard-disable list and the payload manifest's text forms,
  twelve functions in 24 copies, and call one copy in the shared file now. The manifest check the
  builder and the installer each had is one function: the builder hands it the pinned VSTO runtime
  and the contract files, and it then holds the manifest to both, as the builder's copy did; the
  installer hands it neither, and it checks the rest, as the installer's did, which compares each
  contract file with the suite's itself and reports a drift. The trust entries' reader takes its
  registry key, where the installer's copy read the script's own.

- 📝 **The Exchange test machine's Office has its 30-day limit reset three times, then needs a key.**
  The maintainer's decisions Q206 (2026-11-18) and Q220 (2026-12-15), in AGENTS.md beside the
  machine's internet exception. Its Office LTSC 2024 was never activated, and past its grace Outlook
  there creates no item through its object model. Q206 set the order in his words: *"a with fallback
  to b with fallback to reporting to me for spla mak keys"*; his Q220 answer goes from the resets
  straight to the key, so Microsoft 365 Apps is no longer part of it. Office's own grace-period
  reset, `ospprearm.exe`, has three uses: on 2026-11-18, on 2026-12-15 and, the last, about
  2027-01-14; after that comes a volume key (SPLA MAK) that the maintainer supplies. Every other
  condition of the exception stands. `QUESTIONS.md` records both decisions with his other answers.

- ♻️ **The test suite keeps one copy of each stand-in, helper and Win32 call its files share.**
  By the maintainer's rule that no code is duplicated (Q154): nineteen test files each declared a
  stand-in for Outlook's connection that runs an operation straight against a fake session,
  seventeen of them byte for byte, and the suite held six more copies of it and of two other such
  stand-ins under four other names. Thirteen declared a stand-in for the search index that answers
  the questions the product asks around a search, in nine bodies that had drifted apart one option
  at a time. Twenty-five files read the test project's folder out of the test assembly in their own
  words, and three parsed the committed example live-test settings the same way.
  `McpServer/OutlookAI.McpServer.Tests/Support/` now holds one of each: `DirectGateway`, which also
  takes the two positions two of its copies had drifted into (Outlook reported as not connected
  while an operation still runs, and every operation refused as by an Outlook that does not answer),
  `DeadGateway`, `RecordingGateway`, `StubIndexClient`, which the three suites whose index answers
  in its own way derive from, `IndexRows`, `RepoPaths`, moved there, and `ExampleLiveSettings`. The
  settings template's tests and `Testbed/host/New-LiveTestSettings.ps1`'s self-test each wrote out
  the same synthetic guest's values, 36 lines of JSON; both read one committed fixture now,
  `Testbed/live-test-settings.synthetic.json`, which check 8 of `check-testbed-references.ps1` holds
  to the template's fields and to `.invalid` addresses. `StoreIndexHashScopeTests` keeps its own
  index stand-in, which answers different questions. Thirteen of the checks that read the suite's
  own compiled code or source carried private copies of the same reading helpers - a walk over a
  method's instructions, the Category=Live trait, a collection attribute's argument, a live test's
  source file and the body of one member in it - and now share `IlReader`, moved there from `T1/`,
  `Traits` and `SourceText`; three of them read the instructions byte by byte, and now walk the
  opcodes as the others did. Smaller copies went the same way: the in-memory prompt registry
  (`FakePromptRegistry`, which also replaces the narrower one `PromptLintTests` kept), the setter of
  a stand-in's out parameter (`ProxyArgs`), settings naming only the hub (`HubOnlyLiveSettings`), a
  PST store's EntryID (`TestFolders.PstStoreEntryId`) and the checks of an over-long subject's
  refusal, which an in-process and a stdio test each wrote out (`DraftRefusals`). Six suites around
  the sweep spelled out the same one-mailbox profile - its SID, store, index prefix and frontier -
  and three of them its mail, its sweep and a session that answers the store list and the sweep as
  well: `AliceMailbox` holds it once. Six more suites take that SID, store, prefix and frontier from
  `AliceMailbox`, where they spelled them out, five of them with the index that holds the store
  alone and the one that holds none, which four and three of them each built. The suite's eighteen
  stand-ins for the COM session are two: eleven that answered the same members - the profile's name,
  its stores, a folder's description and, all but one, the freshness sweep - three of them word for
  word, are one `StandInSession`, on which a test scripts any other member it needs, such as an item
  read, a conversation walk or the folder lists; and seven that handed every call to a fake of the
  test's own, three of them giving each unanswered out argument and result its default, are one
  `ForwardingSession`. The live tier went the same way. Its test tag is spelled once, in
  `LiveOutlookTestMailer.TagText`, which the bracketed subject tag and the test-folder prefix are
  made of, and the mailer's twelve inline ordinal tag checks, and four more elsewhere, now ask one
  ordinal predicate, `CarriesSubjectTag`; the reading filters that leave test items out of a search,
  a census or a ground truth ask `MentionsSubjectTag`, which ignores letter case as each of them
  did. A test's tagged subject is built once (`TaggedSubject`), the subject the signature work's
  Outlook-made draft gets since among them. `LiveDraftChecks` holds the draft suites' reads of a
  draft and of where its body sits, which seven suites restated in up to four copies each;
  `LiveDraftCleanup` deletes their drafts and proves none is left; the folder suites' clean-up and
  zero-artifact proof are methods of the fixture they share, the move/archive suite's and its stdio
  test's since too; the two post-suite sweeps run one proof,
  `LiveArtifactSweep.ProveNoTaggedArtifactRemains`; `AuditLines` reads the audit lines six suites
  counted, each still naming which log; the stdio suites read the tool surface through `ToolShapes`
  and write and read the wire through one `McpWire`, which the stdio client and the conformance test
  each wrote out; the corpus helpers live in `HubCorpus`, scratch files go through `ScratchFiles`, a
  store's id through `LiveIds`, an index scope through `LiveIndexScopes` and the registry through
  `RawRegistryValues`; and four fixtures read the test project's folder through `RepoPaths`. The
  live tests make the window calls the product makes too through Core's `NativeWindows`, where six
  of their files declared their own - 24 declarations, with two copies of its `RECT`, five of its
  callback and four of its constants - and `TestWin32` declares the calls only tests make: the
  screen capture's, and those two or three test files each declared, a foreground window, a child
  walk, a window's text and a posted message among them. Two test helpers that wrote bytes as hex by
  hand use .NET's own writer. More small copies went on 2026-12-28: five signature tests ask
  `SignatureText` for a Windows code page, where each registered them itself, one stand-in for a
  profile's account registry serves both files that had one, the two tests of the compromised
  certificate read the installer through `InstallerScript`, three live tests delete a draft through
  `LiveDraftCleanup`, and the pointer moves through `TestWin32`. Since 2026-12-29 the live test
  mailer opens Outlook, finds a mailbox in it and lets go of both in one place, `WithStore`, where 35
  helpers each wrote that out. Five tests that clear away the mail they sent, two of them with the
  same loop of three tries, do it through `LiveDraftCleanup`, and the live tests find the window of
  an Outlook object through `NativeWindows.WindowOf`, as the product does, where two files declared
  the interface for it once more. No test changed what it checks: the build machine ran the same
  tests, by name, before and after each step, and the 164 live test methods are the same 164.

- ✅ **The draft tests read where Word lays out a reply's text, and check no draft became a form.**
  The reply, reply-all and forward tests now read Word's own layout of each draft and fail when its
  first paragraph has a top border or its text or signature is not above the quoted header block
  (Q209 (a)), with and without a signature. They also read every new draft's, reply's and forward's
  message class and the properties that make a form of its own, because a draft that has one is sent
  with a `winmail.dat`. Only MAPI's own "not found" means that such a property is absent, and any
  other failure is named. Until 2026-12-28 a property Outlook would not give counted as absent, so
  the check found no form in any of the measured drafts that had one, while copies of ten of them,
  read outside Outlook, each held one of the four properties it asked for. Two more are asked for
  now. One of them is a flag, the only one Outlook gives: set on 72 of 72 such drafts and 0 on 25 of
  25 others. It decides, and a test fails when it cannot be read. `T1/FormPropertiesTests` holds the
  check to it. What rested on it is corrected with a
  date in `QUESTIONS.md` (Q149, Q208 and Q223) and in `Docs/research/q149-draft-text`. The pin test
  checks that connecting makes no hidden window and that a session is listed while it is connected
  and gone once it ends; the disconnect test expects the close of Outlook's only window to end it,
  with no pin to hold it. `T1/OutlookSessionRegistryTests` pins every rule of the session list and
  its file, `T1/QuoteSlotRulesTests` where the text goes, and the source checks that connecting
  makes no pin and that a draft gets its editor only through the decided route.

- ✅ **A live run that starts Outlook closes Office's activation wizard and records it.**
  Past Office's 30-day activation grace, which the Exchange test machine's real clock has crossed,
  every start of Outlook with a window raises the modal Microsoft Office Activation Wizard before the
  main window, and the main window waits for it: one start sat 277 seconds on 2026-11-17 until it was
  closed by hand. The script that starts Outlook for a run now closes that one window with its own
  Close button, says so, and fails if it stays up, and the run's summary records how many times it
  was closed. On that machine the runner also starts Outlook no sooner than 240 seconds after a boot:
  started 38 and 79 seconds after one, Outlook put its programmatic-access prompt in front of the
  first address read although the antivirus read up to date, and started 2 and 8 minutes after one it
  did not. Past the grace Outlook there also created no item through its object model, from 2026-11-17
  until the grace was re-armed on 2026-11-18.

- ✅ **The Exchange test machine leaves out tests that set a signature, as Outlook there can roam it.**
  A signature or a default signature set on the test account could be carried into the mailbox,
  where no sweep removes it (Q147, decided by the maintainer 2026-11-17). Measured on 2026-11-18,
  Office LTSC 2024 does roam them once Office's connected experiences are switched on, so it stays
  this way (Q221): the tests that write a signature or touch an account's default declare a
  capability, `LocalSignatures`, which that machine's filter leaves out, and the test-side MCP
  client there refuses `manage_signature` whatever its action. The two Outlook test machines run
  those tests. Thirteen tests in seven classes made a signature without saying so, and one more
  changed one through `manage_signature`; they carry the mark since 2026-12-28, and a T1 test fails
  one that makes a signature without it.

- 📝 **An agent may sign in to Outlook on the web on the Exchange test machine, on six conditions.**
  The maintainer's decision Q161 (c), 2026-11-17, now in AGENTS.md beside the machine's internet
  exception: that machine only; the test account only, never the real mailbox; Windows' own browser,
  Edge; the password and the code typed as keystrokes from the host's encrypted store, as the sign-in
  script does; "Stay signed in" and device registration declined; signed out afterwards and the
  machine restored to its checkpoint. It exists to measure roaming signatures.

- 📦 **The release page lists each change's icon and headline, linked to its full entry.**
  The maintainer decided it on 2026-10-03 (Q123), in his words: *"copy the release notes style and
  system and rules from the BrowserAI repo"*. Every changelog entry now opens with one of twelve
  icons, then a bold one-sentence headline, then the whole of what happened, under Keep a
  Changelog's groups. The GitHub release no longer pastes the section: `Tools/Publish-Release.ps1`
  makes the body from each entry's icon and headline, with a *read more* link to that entry's own
  lines in the tagged changelog, so a release page stays readable however much a release holds. On
  the day of the change this release's section was 157,366 characters, over the 125,000 GitHub
  accepts for a release body, and its body came to about 43,000. The script refuses an entry, a
  group or a legend that breaks the rules, a released section that changed, and a character on the
  release page that a person does not type, such as an em dash; `-CheckChangelog` checks the
  changelog on its own, and the build VM checks it on every run. The 216 entries written since
  v3.1.0.325 were converted: each one's opening sentence became its headline, and the rest of its
  text was kept word for word.

- 📦 **Releases are built, tested, signed and published on the maintainer's own computer.**
  GitHub's servers no longer build them. Installers are signed with the same OutlookAI certificate
  as before, so a copy you already have accepts a new release as its update, as before. What goes is
  the GitHub build-provenance attestation that releases used to carry, which only GitHub's own build
  service can make. Nothing else runs on GitHub either, by the maintainer's decision of 2026-10-03:
  the workflows that built every pull request, scanned the code with CodeQL and reviewed its
  dependencies are gone, and so are Dependabot's update requests. Builds and checks run on his
  computer, and the tests run on his test machines.

- ♻️ **The add-in and the mail server share one copy of the signature and draft-writing code.**
  The signature catalog; the signature environment, which is the folder, the policy, roaming and the
  Office build; the rule that chooses a draft's signature; the readers of the profile's accounts and
  of Outlook's profile keys; the conversion of HTML to text; and the readers and writers of a
  signature's three renditions and its pictures move from `OutlookAI.Core.Services` and
  `OutlookAI.Core.Text` into `OutlookAI.Core.AddIn` (`McpServer/OutlookAI.Core/AddIn/`), the one
  part of Core the add-in may use (Q164 (a); the code-sharing refactor's stage S4, Q154). So does
  the code that reads and writes the regions of a compose document - the draft, the signature region
  Outlook marks `_MailAutoSig` and the quoted original it marks `_MailOriginal` - which the server
  had ported from the pane and fixed since, now `ComposeDocument`, with a choice between the
  server's soft line breaks and the pane's paragraphs, and with the rule that puts a reply's own
  text above the quoted message's header block (`QuoteSlotRules`, Q209 (a)); the release of a COM
  reference, the test for a failed COM call and a COM object's identity, now `ComObjects`, to which
  `OutlookComSession`'s members of those names forward; the reading of a mail's recipients with the
  SMTP address where Outlook knows one, now `MailRecipients`, which also replaces the server's two
  copies of that loop; and the Win32 window calls, now `NativeWindows`, which three files declared
  for themselves, each a different subset. The server and the tests use all of it from there,
  unchanged, and T1 `ComChildObjectReleaseTests` reads `ComposeDocument` for a discarded
  `Bookmarks.Add` as it read `OutlookComSession`. The add-in uses it in the place of its own copies:
  `SignatureStore` is gone, the task pane reads and writes a draft through `ComposeDocument`, reads
  recipients through `MailRecipients` and releases through `ComObjects`. Inside the add-in, the five
  handlers that each handed an event from another thread to their window share `UiThread.Post`, the
  pane's three edits and "Select the best signature" run in one scaffold around the compose
  document, `RunDocumentActionAsync`, where each wrote it out, and the settings dialog's prompt
  sections build their row of controls with the dialog's own button-row helper. Nothing in the
  namespace attaches to Outlook, starts a COM thread or opens the search index, and check 15 holds
  that for every file in it.
  The word the draft tools read as "no signature" and the refusal a signature request can end in
  move with the rule, out of `SignatureManager`, which stays where it is: it writes signature files,
  and only the server does.

- ♻️ **The files the add-in shares with the mail server are in one library, OutlookAI.Core.**
  The MCP server, Core and the test project compiled fourteen of the add-in's source files as linked
  copies: the registry contract between the add-in and the server, which holds every registry key
  and configuration name they exchange, so that renaming one can no longer leave `outlook_health`
  describing something that is gone; the Office version, the signature folder rule, the offline
  periods, the MCP configuration surgery and the decision when to act on it, the prompt store, its
  defaults and its checks, the update schedule, the tuning reconcile, and the Cached Mode settings
  with the seam for an account's offline period and the removal of what an earlier version wrote as
  policy. They are OutlookAI.Core's own now, public in `OutlookAI.Core.AddIn`
  (`McpServer/OutlookAI.Core/AddIn/`); the add-in uses them from the `OutlookAI.Core.dll` installed
  beside it, and nothing is linked into Core any more (Q163 (a)). The server's own copies of the
  reader of `~/.claude.json`, the expansion of `${VAR}` references and the comparison of paths are
  gone. The add-in's registry root is one constant,
  `AddInServerContract.AppKeyPath`, which the tuning, registration and prompt keys are built from.
  The add-in's own reader of `~/.claude.json`, built on `JavaScriptSerializer` where no test could
  load it, is gone as well. Check 15 holds the namespace to its rule with fourteen files in it, and
  the guest installer's 41 pinned lines, the payload's two contract files and checks 4, 12 and 13
  follow the files. `Tools/Switch-AddInBuild.ps1 -BuildOnly` built the stage's three code commits
  and both merges with master, and left the host unchanged. On `OutlookAI-Unindexed`, in four passes
  alternating with the build from before the add-in referenced Core, every start reached
  `ADDIN-READY`, and the load times Outlook recorded differed more between two passes of one build
  than between the builds: 3.9 and 4.6 s for the first start after an install and 0.8 to 1.7 s after
  it, against 4.2 and 5.9 s and 0.7 to 1.4 s (runbook section 2.3). Since 2026-12-15 RegisterAI
  writes the entry in Claude Code (Q250, Q252): the add-in's writer and its question went, and
  `McpRegistrationDecision` with them.

- ♻️ **The add-in uses the mail server's shared library, OutlookAI.Core, and one namespace of it only.**
  Until now the add-in kept its own copies of logic the MCP server has in Core, because it did not
  reference Core (v3's "Phase-6 no-coupling choice"). Q154 (b) ended that, and this was the
  refactor's first stage, plumbing only, which changed nothing the add-in does.
  `OutlookAI.csproj` references Core's net48 build (Q167 (a)) and keeps two of the scripted
  builds' global properties out of Core's build: `PrepareForRunDependsOn` names a VSTO target Core
  does not have, and `DefineConstants` would replace Core's own `NETFRAMEWORK` symbol. Both add-in
  build scripts, `Testbed/host/Publish-AddInPayload.ps1` and `Tools/Switch-AddInBuild.ps1`, restore
  Core's packages first with MSBuild's `/restore`; guard 1's evaluation still runs no target and
  restores nothing, and their self-tests check both. `OutlookAI.slnx` holds Core, so F5 in Visual
  Studio builds it. The installer carries `OutlookAI.Core.dll` and
  `System.Reflection.DispatchProxy.dll` beside `OutlookAI.dll`, both listed and hashed in the signed
  add-in manifest, and a release stamps its version into that copy of Core as well. Core's
  `System.Data.OleDb` package adds nothing there: on .NET Framework its assembly only forwards to
  the framework's own `System.Data`, which Core's net48 build references instead. The add-in may
  use only the namespace `OutlookAI.Core.AddIn`, and nothing in it may attach to Outlook, start a
  COM apartment thread, open a MAPI session or open the search index (Q164 (a)), because the add-in
  runs inside Outlook's own process. `Tools/Checks/check-pinned-constants.ps1` check 15 holds that
  rule, and T1 `AddInCoreReferenceTests` the shape of the reference. Measured 2026-11-18: both build
  scripts built the add-in and left the host unchanged over 318 lines, the installer grew from
  43,159,206 to 43,435,319 bytes, and a commit from before the reference still builds, its restore
  finding nothing to do. On `OutlookAI-Unindexed` the build installed from `CP-08` and reached
  `ADDIN-READY` three times in a row, as master's did; Outlook recorded its loads at 2.11 and 2.13 s
  against master's 1.75 and 1.72 s, on a host running three build VMs, which two samples do not settle
  (runbook section 2.3, the last record).

- 📝 **The documents and the TODO list name no real person, address or machine any more.**
  They quoted (Q189) the maintainer's computer name, his user name in paths under his profile, his
  personal and business addresses, the item counts of his mailboxes, a colleague's first name, and,
  in AGENTS.md, the Exchange VM's real mailbox. They now say "the maintainer's workstation",
  `C:\Users\<user>\`, addresses under reserved domains, rounded counts, "a colleague" and "the
  Exchange VM's mailbox". The Exchange VM's runbook section, `Testbed/README.md` and
  `Testbed/testbed.json` call its real mailbox `bystander@exchange-vm.invalid`, the name its live
  tests use for it. `Testbed/MEDIA.md` and the runbook call the Office configuration the workstation
  was built from `Workstation.xml`. On 2026-12-29 the counts that were still exact were rounded to
  two digits as well: in the documents, in remarks in the code, and in what four test classes of the
  mailbox count check put into a folder. The same day two senders' names that a measurement had
  searched for, the kind of alert mail one mailbox gets and that mailbox's own name went out too.

- ✅ **Tests use placeholder stores, names and addresses instead of real ones.**
  Twelve tests named their example stores (Q189) after the maintainer's own Outlook profile: his
  address, his name and a real archive's file name. They now use `maintainer@personal.invalid`,
  `Alex Example` and `Archive Old.pst`, which test the same things - case, spaces and dots in a
  store name. Eight more used a third party's shared mailbox as the store in audit-log lines, a
  delegate's first and full name as store names, the maintainer's name in a signature and his
  surname as a sender to search for, and toy addresses at real domains, as two newer signature tests
  did too. They now use `shared-mailbox@exchange-org.invalid`, `Ann` and `Ann van Example`, `Alex
  Example`, `example` and addresses under `example.com` and `b.example`. Five live-test comments say
  "the hub" where they named the shared mailbox, and one no longer gives the item counts of a real
  mailbox. The testbed scripts' self-tests refuse a made-up workstation, `devuser` on `DEV-PC`,
  instead of the maintainer's own user and computer names. The baseline of
  `Tools/Checks/check-personal-data.ps1` came down with every such change, to one test address that
  a measurement gave back a character short.

- ✅ **The Outlook test machines run every test at a frozen time, so their test mail never ages.**
  Decided by the maintainer on 2026-10-03 (Q130). Each machine rests on a checkpoint taken with
  Hyper-V's time synchronisation off, which `Testbed/testbed.json` names, so every run starts at the
  same instant just after its test data's date. Before, the indexed machine's 160,000-item
  measurement mailbox would have stopped every run after 2026-11-01 until a 1.5-hour rebuild, and
  the hub, the mailbox the tests write to, aged out within days: the check that the search index
  reports its newest mail at the right time can only catch a time-zone mistake while that mail is
  under an hour or two old. A guard checks the clock before a run starts, a restart is refused or
  re-frozen, and the 30-day timing check reads the 30 days before the measurement mailbox's own
  date. Both machines passed their whole live tier from the first frozen checkpoints, 127 of 127 and
  81 of 81. `Testbed/guest/Reset-HubPopulation.ps1` rebuilds the hub for a new frozen checkpoint and
  before a run from any other; the time-zone check fails and names that script when the hub is too
  old, where it used to pass without proving anything, and the settings script refuses a test
  machine whose settings do not name the mailbox the hub is rebuilt from. Windows itself still moved
  such a clock. While no time service is in control it compares its clock with the VM's hardware
  clock about once an hour, from an hour after boot, and corrects any gap over a minute; the
  hardware clock follows the host's real time, and every frozen checkpoint was taken less than an
  hour after its boot, so any run longer than 38 minutes (the unindexed machine) or 54 minutes (the
  indexed one) after the restore met its clock jumping about 46 days to the real date, and leaving
  summer time. Measured on a copy of the unindexed machine: the clock jumped 43.6 minutes after the
  restore, and with periodic time adjustment enabled at the normal rate right after it, one call, it
  did not move in the 52 minutes watched. Since 2026-12-15 `Testbed/host/Invoke-LiveTierOnGuest.ps1`
  makes that call through `Testbed/guest/Set-GuestClockHold.ps1` after every restore of a frozen
  checkpoint, reads it back, and runs no tests when it did not take; `summary.json` records the
  state. Its self-test and the new script's pin the line between them, the verdict and where the
  step stands. Runbook section 4.5c is the record; baking the same change into new frozen
  checkpoints waits for the next refreeze.

- ✅ **The build machines run the test suite in UTC, and refuse to run in any other time zone.**
  GitHub's UTC runner used to catch time-zone bugs, the way the Q95 one was found, and it went with
  the CI. The checkpoint each build machine starts from is set to UTC (Q126), the runner refuses a
  guest in any other zone, and the first runs passed 3,818 of 3,818 with no zone bug found. Tests
  that use the machine's own zone as the other one prove less there, so they run again in Central
  European time (Q144).

- ✅ **The test machines stay switched off unless they are in use.**
  New ones no longer start with the computer, and are saved to disk rather than shut down when it
  stops, so a restart leaves them using no memory.

- ✅ **Whether an item opens by its search-index ID alone is checked per kind of mailbox.**
  On an Exchange mailbox such an ID is refused; in a local data file the same ID is the item's own
  and opens. One check held both kinds to the first, so it failed on every test machine and could
  only run on the maintainer's own computer. It is two halves now (Q74): the Exchange half runs on
  the Exchange test machine, where the ID was refused as recorded in 2026-07, and the other on the
  indexed test machine, where it opened the item itself on 2026-10-03. The run lines for the test
  machines leave out Exchange-only checks by a name that is computed, not typed, and the build fails
  if a written copy stops matching it. Nothing that ships to users is affected.

- ✅ **No test that needs a real Outlook runs on the maintainer's own computer any more.**
  That is where they all ran until this release, against his real mailboxes, one of them set aside
  for what the tests write. The test machines run them now, and since 2026-10-03 the code refuses
  the rest (Q116 (a)): a computer whose test settings declare it the reference machine, or declare
  nothing, as his do, is refused before a test touches a mailbox, starts Outlook or starts the mail
  server. The guards that made it read-only a few days earlier stay beneath that refusal (Q74).
  Every write a check attempts there is refused, his designated test mailbox included, and the
  permission that let two checks create and delete a draft in his other business mailboxes is gone.
  A check that talks to a real copy of the server over its standard connection refuses, before
  anything is sent, every tool not known to be read-only - drafting, sending, moving, archiving,
  signatures, saving attachments and opening windows - and a tool nobody has classified is refused
  the same way, so a new tool has to be classified on purpose. And when the guard that watches for
  lost mail suspects a loss there, it counts the mailboxes again twice and starts no second run of
  the checks, which ignored the original selection, included checks that write, and could never have
  turned the failure into a pass. The two checks that search a folder of a delegate mailbox are in a
  group that creates and removes nothing. They need a mailbox that somebody else shares, which no
  test machine has yet, so no machine runs them for now. Nothing that ships to users is affected.

- ✅ **The mailbox test suite runs on the test machines without administrator rights.**
  That is how the product itself is built to run. The tool that runs work in a test machine's
  logged-in session could only start it with administrator rights, and an Outlook started that way
  never uses Windows Search - so on the machine meant to have an index, nothing a test created would
  ever have been found, and the suite would have read that as a slow indexer. That tool now takes a
  run level: administrator rights stay the default, because the installers that go through it need
  them, and the suite now runs without them. It warns when an Outlook is already running at the
  other level, which the work could not talk to, and work asked to run without administrator rights
  refuses to start at all if it gets them anyway. Every test and helper the suite runs was checked,
  and none needs administrator rights. Nothing that ships to users is affected.

- ✅ **The live tests check that entries without a received date cannot push mail out of a search.**
  A search asks the index for the newest mail first, and the index gives a contact no received date,
  so it was open where contacts sort against mail. The checks of that measure real entries now, in
  the two small mailboxes of the indexed test machine (D62 (b)): four calendar entries, four
  contacts and four tasks in the hub, which the tests write to, and fourteen of each in the
  bystander, which no test may change. Before, they passed on mailboxes that held none. Outlook
  gives every such entry a received date when it is saved into a data file, and refuses to remove
  it; the index shows that date for a calendar entry or a task and none for a contact, so the
  contacts are what the checks measure. The calendar entries and tasks are dated by the mailbox's
  own plan, older than every mail item in it: they can never become the newest item a check reads,
  and where each one sorts is the same on every rebuild. Building one refuses if Outlook will not
  keep the date written to it, and the wait for the search index refuses until the index dates every
  one where the plan does. Unsent drafts were left out on purpose: Outlook would first write each
  one into a different mailbox. The check that undated entries cannot push mail out decides by
  arithmetic and not by luck (D74): it counts the undated entries a mailbox holds and sizes its
  search so that they always out-number the spare results the search fetches, runs the same search
  without the safeguard to see whether the safeguard decided the answer, says so, and fails if two
  otherwise identical searches disagree about where undated entries sort. The unindexed test
  machine, where those checks do not run, keeps its mailboxes without such entries.

- ✅ **The search-index speed checks are timed against the largest indexed mailbox on the machine.**
  They used to take the first one listed. On a test machine the first is a mailbox of a few dozen
  mails, where a two-second limit is met by construction; the indexed test machine's measurement
  mailbox stays at 160,000 items so the limit means what it does on a real one. That mailbox now
  exists: 160,000 items, built into a new data file on the indexed test machine in under an hour and
  a half, and every one of them in its search index. That machine's tests check only its 30- and
  60-day spans of mail for staleness, because none of them asks it about the last seven days, and
  since its clock is frozen it needs no rebuild. The script that checks a test machine's index state
  now gives an index of that size the time it needs to be counted, instead of giving up after 30
  seconds and reporting the index as missing.

- ✅ **Mailbox tests that act on a real Outlook profile need a go-ahead for that run and computer.**
  A test selection that merely happened to include one of those tests could reach a real mailbox by
  accident - and nearly did: a run meant for a handful of offline checks picked up three of them,
  stopped only because that copy of the project had no mailbox settings in it. Those tests now
  refuse to start, before touching anything, unless the run sets `OUTLOOKAI_LIVE_OPT_IN` to the name
  of the computer it is running on; a value saved permanently in the environment, or naming another
  computer, is refused as well. The refusal says what the setting is for, how to give it on a test
  machine, and that the maintainer's own computer runs none of these tests; a new check proves from
  the compiled tests that none of them can start any other way. Nothing that ships to users is
  affected.

- ✅ **Every script that changes a test machine refuses to run on any other computer.**
  Seven of them still changed whatever computer ran them. One renames a data file in whatever
  Outlook profile is open, and its own description claimed a check it did not make, so run by
  mistake on the maintainer's own computer it would have renamed a real mailbox. Others build the
  20,000-item measurement mailbox, time a sweep of it, finish a freshly installed machine's
  language, regional and power settings, or run every Outlook step on a test machine by installing a
  scheduled task. All of them now refuse before they touch anything, even when only asked what they
  would do. Each refusal was proven on the maintainer's own computer: every script refused, and
  every setting each would have touched read back unchanged. The project's checks fail the build if
  a test-machine script that changes something stops checking first, or checks only after it has
  already changed something, and the list of scripts excused from it is empty. The first-logon
  script travels alone on the installation disc and cannot borrow the shared check, so it carries
  its own, matched to the account and machine names the test machines are built with; a disc with a
  computer name it would refuse, which gave a machine that stopped about seven minutes into an
  unattended install, is no longer built. Building a test machine from scratch also left its
  password on disk in plain text for good: the disc image that installs Windows carries it, and the
  machine's first checkpoint was taken with that disc still in, so the file could never be deleted.
  The build now ends with a step that waits for Windows to finish setting itself up, takes both
  discs out, takes that first checkpoint without them, and only then deletes the password-carrying
  image - and refuses to delete it while anything on the computer still depends on it. The build
  machine and the Exchange test machine were built that way. The two Outlook test machines were
  built before it, so their images stay until those machines are rebuilt, and the image builder
  refuses to overwrite one by accident. Nothing that ships to users is affected.

- ✅ **The measurement-mailbox builder refuses up front when it cannot possibly succeed.**
  It needs two things that nothing checked: the default mail profile must be the one with no mail
  account in it, and Outlook must already be running and warmed up. The only build that ever worked
  satisfied both by accident, which is why it looked repeatable and was not - and why five
  consecutive attempts failed for two different reasons that looked alike. It now checks both before
  touching anything, reports every failing condition and not only the first, and prints the
  four-step recipe that works. It deliberately does not fix either one: quietly rewriting which
  profile is the default would change the machine out from under whatever runs next. The measurement
  tools also name the mail profile they used, and say where it came from, when they refuse to write
  into a mailbox they cannot vouch for and when they succeed: they pick their profile themselves and
  not whichever Outlook happens to be open, so naming only the mailbox left out the useful fact.

- ♻️ **Each live test carries a label for what it needs of the machine it runs on.**
  One flag says that a test needs a mailbox, and one short list, written on the test itself and not
  on the file it sits in, says what else its machine must have: a search index, a mail account, mail
  that really travels, a second mailbox. The test machines' filters are computed from it, and the
  build fails on a live test that carries no such label. Read that way, six tests need a mailbox
  shared by somebody else, which no test machine has. Nothing about any test changed; only what it
  says about itself.

- ✅ **The live test suite runs under the same time limits as the product.**
  Those tests ran against a code path where none of the limits existed, which is both a coverage
  hole and the likely reason a live test run once hung with nothing to stop it.

- ✅ **The test-machine scripts make you name the machine they act on.**
  Several of these machines exist side by side, and the scripts that build, copy into and reach into
  one each used to assume a machine nobody had named. A command without a name now asks for one or
  fails, and the stored credential is pinned to no machine. The live runner takes a name or a kind,
  and with a kind it uses whichever copy of that machine is free (`-VMName`, `-Kind`). The one
  script that sweeps every machine to reclaim the host's memory keeps its list of all of them,
  because sweeping all of them is the point.

- 📝 **The test machines run a newer Office than the maintainer's own, by choice.**
  It is about 3,600 builds newer, and that is accepted, not fixed. The test machines otherwise copy
  the maintainer's setup deliberately, so this is an exception and is now written down as one,
  together with its practical consequence: a difference in Outlook's version is the first thing to
  suspect when a test behaves differently on the test machine than on the maintainer's. The licence
  clock of the test machines comes from how they are licensed, and is not something anyone using
  this product experiences.

### Removed

- 🗑️ **OutlookAI looks for Outlook's settings in one place, that of Outlook 2016 and later.**
  Every Outlook it supports, from 2016 to LTSC 2024 and Microsoft 365, keeps its settings under
  version 16.0, and no later version is coming. Setup also wrote the line that keeps Outlook from
  switching a slow add-in off for Outlook 2013 and for a version 17 that never came, and the sidebar
  looked for the colour theme of those two as well. An uninstall still takes away the lines an
  earlier setup wrote for them. Outlook 2013 is not supported, and `outlook_health` says so when the
  Outlook on the PC is older than 2016, by the version of Outlook's own program.

- 🗑️ **`search` has no full scan any more: its `exhaustive` argument is gone.**
  `exhaustive: true` read a mailbox's folders through Outlook in place of the Windows Search index.
  It needed a store with a folder or a date, stopped after two minutes with whatever it had, and
  where Windows Search held the mailbox it matched its terms through that same index, so it could
  miss the mail it was asked to find. The maintainer decided on 2026-12-25 (question 260) that
  Windows Search does the searching and Outlook reads only the newest mail. A call that still passes
  `exhaustive: true` is refused, saying so: the MCP library drops an argument no tool has without a
  word, and the caller would have taken an ordinary search for a complete one. `exhaustive: false`
  still passes. A mailbox Windows Search does not hold, such as a data file it has not indexed,
  could be searched only that way. A search of it is refused now and says what is wrong and what
  helps, or the mailbox is left out of searches after your yes. The result block `exhaustive` went
  with the scan.

- 🗑️ **`outlook_health` no longer looks at Claude Code's file itself.**
  `registration.status` and `registration.registeredCommand` were about Claude Code alone, so a
  server that Codex had started read `absent` while it was registered there. What every app holds is
  in `registration.registerAi`, with the command as written in `clients` and the server that answers
  in `registration.runningFrom`. `registration.addInStatus`, `addInHealed`, `addInLastReconcileUtc`
  and `addInResolvedServerPath` came from the add-in's writer for `~/.claude.json`, which is gone
  (Q250, Q252). The apps a person switched off, and each app's last check, are in
  `registration.registerAi.switchedOff` and `registration.registerAi.lastPasses`.

- 🗑️ **The add-in no longer starts Claude Code to warm up, at Outlook's start or after an action.**
  Its warm-up ran `claude -p` from inside OUTLOOK.EXE at each Outlook start, the starts OutlookAI's
  server makes for an agent included, in system32 when Outlook was started over COM, and the process
  did not stay warm: on 2026-11-15 it sent the prompt "-" to the model and exited 3.3 s later.
  Decided by the maintainer on 2026-11-18 (Q182 (a)). Every sidebar action also started one for the
  next, after a success, a failure or a timeout. Those did not stay warm either: of the add-in's 227
  actions recorded on the maintainer's PC from March to December 2026, 221 were followed by a
  warm-up that sent its bare "-" to the model 3.7 to 9.6 s later, a model request for nothing, and 6
  by another action within 3 s that could use it. Claude Code is now started by the request that
  needs it, and the mechanism is gone. Decided on 2026-11-30 (224 (a)).

- 🗑️ **`move_mail` no longer creates folders, and no tool takes a folder path or a store name.**
  `move_mail`'s `create_folder` and `store` arguments are gone (Q134 and Q135, decided by the
  maintainer on 2026-10-11): a folder is made with the tool `create_folder`, and the target folder's
  ID names its store. Its target is checked once, before any mail moves, so a move into Deleted
  Items or the Outbox is refused with nothing moved, and nothing is left behind; a move by path used
  to make the missing folders before that check, and could leave a new folder in Deleted Items that
  the refusal did not mention. The `store` and `folder` arguments of `search`, `thread`,
  `list_folders`, `goto_folder` and `show_search_results` are gone too, replaced by `store_id` and
  `folder_id`. A call that still passes one is refused, naming what replaced it. The two answers
  that advised narrowing a search with `store` or `folder` name the new arguments.

- 🗑️ **The mail server's search loses a switch for attachments alone, which no tool offered.**
  Only the project's tests could set it. It went through the newest 5,000 entries of a mailbox for
  those of attachments, so where few mails have one, as in the test machine's mailbox of 160,000,
  the search was refused. An agent finds a file by its name or by the words in it, and the live
  tests that listed attachments now search for one by its name too.

- 🗑️ **The project's mailbox console loses its commands for the July 2026 incident.**
  The maintainer closed that incident (Q170), so `OutlookAI.RemediationTools` no longer has `audit`,
  `refile`, `purge` and `dedupe`, nor the decision rules, mailbox helper and MCP client only they
  used, nor their T1 test. What the test machines use stays: the corpus and fixture-population
  commands, their COM session and their STA runner, all of which still build. The corpus tests that
  proved the corpus tag apart from the artifact tag now read the live tier's own tag and sweep
  fragment, the definitions the sweep matches with, instead of the incident tool's copy.

### Fixed

- 🐛 **OutlookAI lets go of a mail's window once you close the mail.**
  Office asks OutlookAI again and again whether the ribbon's "AI Assistant" button is pressed, and hands
  it the mail's window each time. OutlookAI never gave that back. Outlook can throw away a window only
  when nobody holds it, so it kept the window of a closed mail hidden, at about 2 MB each. It showed when
  the mail server had Outlook take a new window for every reply, as the next entry tells: 15 replies
  that were each shown and closed left 15 such windows in Office LTSC 2021. Now OutlookAI gives each
  window back, and 90 such replies left none. v3.1.0.325 holds the windows too, read in its code. It
  makes its replies in the window Outlook already has, and without the new window for each reply 15
  replies left none before this repair either.

- 🐛 **Outlook no longer crashes now and then while the mail server makes a reply or a forward.**
  The fault is Outlook's own. It opens every mail that nobody sees in one hidden window, makes the
  mail server's replies and forwards there too, and takes a new window after 66 mails. Once a mail
  with a picture, such as the logo in a signature, has been drawn in that window, Word keeps a note of
  that page after the mail is closed, and works by it at the next reply. By then the memory the note
  points at can be another's. Mostly nothing is seen of that, and now and then Outlook crashes, as
  Office LTSC 2021 did once in a live run on 2026-12-30. Changing a draft twice and then answering a
  mail is enough for it. The mail server now opens two empty mails unseen before each reply and
  forward and closes them unsaved, after which Outlook takes a new window. After mails with both an
  Office object and a chart in them Outlook can keep the old window all the same. Then the mail server
  opens three, and the old window was gone 4 of 4 times. With Windows set to stop Outlook at the first
  use of memory it had given back, Office LTSC 2021 made 262 replies and forwards without a crash, and
  crashed at the third one after this was switched off; Office LTSC 2024 made 77, and then crashed at
  the first. A reply takes 0.1 to 0.3 seconds longer. v3.1.0.325 makes its replies in the same window,
  read in its code.

- 🐛 **A draft that Claude opens while you work in another program has its AI pane.**
  Outlook shows a new mail in the window of the last one. When that last mail closed while another
  program was in front, as when Claude throws a draft away and writes another, the next one had no pane,
  also not once you came to it: only the ribbon's "AI Assistant" button brought it. The pane came with
  Outlook's word that a window had become the active one, and Outlook never says that of such a window.
  Now OutlookAI also looks at a new mail's window itself, twice a second, until it is on the screen. A
  window that stays hidden, in which the mail server writes a mail you do not see, gets no pane, and a
  pane that could not be made is tried again. Measured on Office LTSC 2024 and LTSC 2021 on 2026-12-31:
  the add-in as it was left the second of two such drafts without a pane for two minutes, and now it is
  there within half a second. v3.1.0.325 has the same fault, read in its code.

- 🐛 **The mouse wheel scrolls the AI pane also while the pointer is over the instruction box.**
  In a low window the pane is taller than the room it has, and the wheel brings its lower buttons into
  view. Over the buttons and over the pane's edge it did. Over the box nothing moved: Windows gives the
  wheel to the box, which keeps it when it has nothing to scroll. The box passes it on now, and scrolls
  its own text once that has more lines than the box shows. Office LTSC 2021 opens a mail on a screen of
  1024x768 in a window of 768x519, where "Edit selection only" is below the edge. A real wheel, turned
  there on 2026-12-30 with the pointer over a button, the pane's edge, the empty box and the box with one
  line, brings that button into view each time. The Tab key did so already. v3.1.0.325 has the same box
  in the same pane, read in its code.

- 🐛 **A web picture in the mail you answer or forward stays the link it was.**
  The mail server puts linked pictures into a draft as pictures, because a signature's picture would
  otherwise stay a link to a file on your PC. It did that in the whole mail, so where Outlook shows
  web pictures, those of the quoted mail became part of your mail too, and it grew with each of them.
  Now only what stands above the quoted mail is put in. v3.1.0.325 has the same fault, read in its code.
  Fetching a web picture tells its sender that his mail was opened, so on a test machine the requests
  to a web server of its own were counted, on 2026-12-29. With Outlook as it comes, which does not
  fetch such pictures, OutlookAI's replies, forwards and changes to them fetched none, and neither did
  "Edit draft" when it gave Claude the draft's pictures. With Outlook set to fetch them, it does so
  itself each time a reply is made or opened, also one that OutlookAI makes, and nothing OutlookAI does
  with the pictures adds a request. A web picture in your signature, or in your own text in a draft
  that the mail server changes, is fetched and put into the mail, so that who gets it sees it.

- 🐛 **An AI reads the text of a mail as it was typed, and not as codes.**
  Every tool wrote an apostrophe, a quote, `<`, `>`, `&`, `+`, a letter with an accent and an emoji
  as a code: `caf\u00E9` for café, `\u002B31` for the start of a phone number. That is meant for
  text in a web page, and an answer never gets there: an AI read the codes, six characters for each
  letter. They now stand there as typed. Two made-up mails show the difference. A Dutch one of 962
  characters with accents took 1,149 characters in the answer and takes 996. The same mail in Word's
  HTML, 5,636 characters, took 8,301 and takes 5,919. A mail in Greek or Chinese took about six
  times its length and takes it once. What nobody can see stays a code: control characters, marks
  for the direction of the text, characters without a width, such as the one that joins two emoji
  into one, and private characters. So a file name that is turned round to hide that it ends in
  `.exe` still shows it. An answer with contacts holds as much as before or more, and stays as far
  below the size at which an app cuts it off: a letter outside plain English counts there for its
  two to four bytes. v3.1.0.325 has the same fault.

- 🐛 **With two mailboxes of one name, a reply and a sent draft use the account of their own mailbox.**
  The account that a reply is written from, whose signature a draft gets and that `send` sends from
  is the one that delivers into the mail's mailbox. It was the first account whose mailbox had the
  same id or the same name. So with two data files of one name, a draft in the second went out from
  the account of the first. The id decides now, over all accounts. The name counts only when no
  account's mailbox has the id and one mailbox alone has the name; else a reply says that no account
  was found (`accountResolved: false`), and `send` refuses the draft. v3.1.0.325 has the same fault.
  Found by reading the code; no machine with two such mailboxes has run it.

- 🐛 **A mail is archived in its own mailbox, also when another one has the same name.**
  Outlook can show two mailboxes under one name: two data files, or a data file called as a shared
  mailbox is. `archive_mail` asked for the Archive folder of the mailbox with the mail's mailbox's
  name, and got that of the first of the two. So a mail in the other could not be archived, and in a
  data file that had no Archive folder one was made. It goes by the mailbox's own id now. So does
  opening, moving or saving from a hit in a shared mailbox, which looked for the mail in the first
  mailbox of that name. Where a name is all that is known and two mailboxes have it, none is taken,
  and the answer says so. v3.1.0.325 has the same fault. Found by reading the code; the tests have a
  made-up profile with such mailboxes, and no machine with two of them has run it yet.

- 🐛 **Of two shared mailboxes with one name, a search answers for the one the index holds.**
  Two organizations can each have a shared mailbox called Info, and one person can have both open. The
  index files shared mailboxes by their name alone, below the account that opened them. v3.1.0.325 went
  by that name too: a search of either gave the mail of the one the index holds, and `list_accounts`
  called both of them indexed. The search check that came after it held both against that one's mail
  and refused, with a repair that could not help. Now the numbers of mails per folder tell which of
  the two it is. A search of that one answers. The other is refused as one the index does not hold,
  with what brings it in and with the offer to leave it out, and a search over everything answers
  once it is left out. When the two hold about the same numbers, both are refused, and the answer says
  that the index cannot tell them apart and what ends that. When the index holds both, a search over
  everything finds the mail of both, and a search of one finds that one's alone. Found by reading the
  code. Tests over a made-up profile hold each of these; no machine with two such mailboxes has run it.

- 🐛 **The mail server keeps no text of the mails it found in Outlook.**
  Every hit stays known for the life of a chat, so that the AI can come back to it. A hit of new mail,
  which the search index does not have yet, stayed there with the mail's whole text, up to 500,000
  characters, and nothing read that text again. So a long chat with many searches held more and more
  memory. Now a hit keeps what finds its mail again and no more. The list itself is not cut
  short: an id that the AI was given would stop working. v3.1.0.325 has the same fault.

- 🐛 **`goto_folder` says that a folder is shown only when Outlook's window shows it.**
  The answer was `displayed: true` as soon as Outlook had taken the request, and which folder its
  window then showed was not compared with the one asked for. It is now, for up to a second and a
  half while the window gets there. When it is another folder, or Outlook does not say, the call
  fails and names what the window shows. `show_search_results` waits for the folder it was given in
  the same way before it searches, because a search of one folder goes over the folder that is
  shown. v3.1.0.325 has the same fault. Found by reading the code; nobody reported it.

- 🐛 **`list_accounts` calls a shared mailbox a delegate, also when it has the name of your own.**
  Whether a mailbox is the one an account's mail comes in was decided by its name, so a shared
  mailbox with the name of an account's own got `isDelegate: false`. It goes by the mailbox's own ID
  now. v3.1.0.325 has the same fault. Found by reading the code; nobody reported it.

- 🐛 **`outlook_health` answers in seconds when Outlook hangs, also while a search waits for it.**
  OutlookAI keeps Outlook's list of mailboxes for five minutes at most, and whoever asked for a new one
  kept every other call away from it until Outlook had answered. With an Outlook that hung and a search
  that waited for it, `outlook_health` stood behind that search, for minutes, though its own question to
  Outlook has 5 seconds. Outlook is now asked without keeping anyone else waiting. Calls of the same
  moment still share one list: the second waits up to a second for the first one's, and then asks for
  itself. An Outlook that Windows reports as hung is not asked for its mailboxes at all, and what
  `outlook_health` then says of each mailbox comes from the index alone, as with Outlook closed.
  And a list that was asked for before Outlook closed is no longer taken for a new one when it comes in
  afterwards. v3.1.0.325 has the same fault, and there `outlook_health` had no time limit at all.
  Found by reading the code. Tests with an Outlook whose list never comes hold it.

- 🐛 **A search hit whose mail has left its folder never opens or moves another mail in its place.**
  A hit was found again in its folder by its title and the time its mail came in, and a time of
  Outlook's was read in two ways: as the clock on this PC, and as if that clock showed UTC. So of a
  report that comes every hour, another one fitted too: in Amsterdam in winter the one of an hour
  earlier, in New York the one of five hours later. When the hit's own mail had been moved or
  deleted, `move_mail`, `archive_mail`, `save_attachment`, `open_in_outlook` and `read` took that
  other mail, and said that it went well. A hit of an attachment took any mail with that title from
  the same two minutes. Now a hit in a data file (.pst) is opened by the id of the mail itself, and
  when that mail is gone, no other can be it. An IMAP mailbox should do the same, which nobody has
  tried: no test machine has one. An Exchange mailbox does not take that id. There a mail is the
  hit's only when its title, its time to the second, its size and its sender are what the search
  index has, and when it is the only one. Otherwise nothing is done, and the answer gives the ids of
  the mails it could be, so that the AI can read them and choose. A hit of an attachment goes by the
  mail it is in. v3.1.0.325 has the same fault. Found by reading the code.

- 🐛 **A search shows an attachment once, also when the search index has two entries for it.**
  Windows Search files each attachment as an entry of its own, and every entry was a hit. When
  Exchange takes a mail that was sent, Outlook can make its attachment anew, with another id and a few
  bytes more, and the old entry stays: for 4 of 12 mails on the Exchange test machine, also after a
  new start of Outlook. So that file stood in the list twice and took the place of another hit.
  Entries of one mail with one name and nearly one size, less than 1 KB apart, are one hit now.
  v3.1.0.325 has the same fault.

- 🐛 **A new mail is not left out because one with its title came in whole hours before or after it.**
  A search and `thread` read from Outlook what the search index does not have yet, and leave out what
  the index has as well. That was decided by the same reading of a time in two ways, so the newest of
  a report that comes every hour could be missing, and nothing said so. Now both times are UTC, and
  two mails are one only when they came in at the same second. v3.1.0.325 has the same fault. Found
  by reading the code.

- 🐛 **The time a mail came in is right in the night that summer time ends.**
  In that night one hour comes twice, and Outlook gives a time as the clock on the wall shows it. A
  mail from the first of the two was taken for one from the second: `receivedUtc` was an hour late,
  and its hit said "moved or deleted" and could never be opened. OutlookAI now reads the time from the
  mail's own property, which is in UTC. v3.1.0.325 has the same fault. Found by reading the code.

- 🐛 **A save of an attachment that fails says why, and names a file only when one is left.**
  `save_attachment` answered `IOException: IOException` when Windows refused the file, which says
  neither that the disk is full nor that the folder may not be written in, and only a number when
  Outlook refused it. The answer now has Windows' or Outlook's own words. It looks at the disk after a
  failure as well: a file that Outlook wrote in part is named, with the advice to check it, and when
  nothing is there the answer says that nothing was written, with the outcome `unchanged`.

- 🐛 **The audit log no longer holds the subject of an attached mail that is saved.**
  Outlook names the file of a mail attached to another mail after its subject, and the audit log held
  the whole path of every file saved, while it is meant to hold no subject at all. Of a mail's file,
  `.msg` or `.eml`, it now holds the folder and `*.msg`; the time and the size on the same line tell which
  file in the folder it is. Any other file is still there by its full path.

- 🐛 **A signature whose name ends in a full stop, such as `Example B.V.`, can be chosen by the AI.**
  The AI names the signature it chose, and the quotes and full stop it may put around a name were
  taken off its answer before that was compared with your signatures. So a name that ends in one
  itself, or stands in quotes, was never found, and the pane said that the answer matches no
  installed signature. Now the answer is first compared as it is, then without those, and then with
  the names without theirs, when that leaves one. v3.1.0.325 has the same fault. Found by reading the
  code.

- 🐛 **A mail window that was open before the add-in started gets its AI pane, and loses it again.**
  Outlook can be open already when the add-in starts: when it was opened while setup was at work, or
  when you turn the add-in on under Outlook's COM add-ins. The add-in then listened only to the main
  window in front. A mail window that was open got no pane by itself, one opened with the ribbon's
  button was not cleaned up when that window closed, and a reply in a second main window got none.
  Now every window that is open is treated as one that opens later, and a mail you are writing has its
  pane at once. Found by reading the code; v3.1.0.325 has the same fault for an add-in that is turned
  on.

- 🐛 **After an assistant changes a draft, you can type on in Outlook's main window.**
  To write in a draft that nobody has open, OutlookAI sometimes activates the draft's hidden window
  for a moment and hides it again. It hid that window from its own process, and Windows then leaves
  the hidden window the active one: Outlook's main window stood in front, and what you typed went
  nowhere until you clicked. As its code reads, v3.1.0.325 does this with every `update_draft` of a
  draft that is not open; since then only a draft whose editor Outlook refuses needs it. Now
  Outlook's own thread hides the window, and the main window has the keyboard again. Measured on
  Office LTSC 2024 with the main window in front: the keyboard was on nothing after 5 of 5 such
  drafts before the change, and in the mail list after 6 of 6 since. With another program in front,
  that program kept the front and the keyboard, both ways (runbook section 4.27).

- 🐛 **A click on the AI pane counts when you come from another program.**
  With another program in front, a click on a button of the pane only brought the mail's window to
  the front, and nothing said that the button had done nothing: you had to click again. Office
  answers for the pane that such a click is to be dropped, and the pane now lets it through. It is
  the same for a click in the box for your instruction, after which what you typed would have gone
  into the mail. Measured on a test machine on 2026-12-29: of 24 clicks the 4 that came from another
  program were lost, and one more in a mail that had just opened. With the repair 12 of 12 such clicks
  counted. v3.1.0.325 has the same fault.

- 🐛 **A click on a button of the AI pane counts in a low window too.**
  When the mail's window is too low for the whole pane, the pane scrolled to the button you pressed
  while you held the mouse down. The button then no longer stood under the pointer when you let go, so
  nothing happened, and nothing said so. Measured on 2026-12-29: v3.1.0.325 loses a click on the middle
  of "Edit current draft" where the pane is 290 to 305 pixels high, which is a mail window of about 460
  to 475 on a display at 100%, and the buttons above and below it have heights of their own. The pane
  now stays as it is while you hold the mouse down, and no click is lost at any height from 200 to 440
  pixels. What the pane says stands under the buttons, which in such a window was out of sight as
  well; the pane now scrolls to it.

- 🐛 **A screen reader says what the AI pane says.**
  The line under the buttons says when an answer is in, what went wrong and what to do, and a screen
  reader said none of it. It now says each new message, and not the running time, which changes every
  second. Two things were needed. The line is marked as one that speaks. And Windows Forms, which
  draws the pane, takes an add-in in Outlook for a program from before it could do this, and then
  tells a screen reader that there is something new without the text: measured on 2026-12-29 with a
  program that listens as a screen reader does. The add-in now says that it is a newer one. With the
  Tab key, "check for updates" came between the quick buttons and the box for your instruction; it
  now comes last, where it stands. v3.1.0.325 has the same fault.

- 🐛 **`after` and `before` go by this PC's time, and a date that can be read in two ways is refused.**
  A `search` with `after` 2026-07-01 began at midnight UTC, which is two in the morning in Amsterdam
  in summer, so mail of the first two hours of that day was missing without a word; west of
  Greenwich mail of the evening before was in the answer. A value without an offset is now the time
  on this PC, as a person means it, and the descriptions of both parameters say so. A value with an
  offset, or with `Z` for UTC, stands for that moment as before. 01/07/2026 was taken for 7 January;
  only the order of year, month and day is accepted now, and anything else is refused with the form
  to use. `audit_log`, which is new, goes by the same rule.

- 🐛 **A new mail that `update_draft` gives another title no longer carries its first one along.**
  Every mail also holds the name of its conversation. By Microsoft's description of the format it goes
  out in a header called `Thread-Topic`, which the reader's mail program can show and sort by. When `update_draft` changed the title of a
  mail that begins a conversation, it put that name back, so a draft called "Complaint" that became
  "Question about my order" still said "Complaint" to whoever got it. A new mail now gets the new title
  there too. A reply or a forward keeps the name and the place of the conversation it answers in, as
  before. Read from an Outlook draft on a test machine, before and after, on 2026-12-28.

- 🐛 **A link with `&` in its address works in a mail an assistant drafts as HTML.**
  HTML writes that sign as `&amp;`, and OutlookAI wrote it a second time: `?a=1&amp;b=2` in `body_html`
  went into the mail as `?a=1&amp;amp;b=2`, and the page was asked for something called `amp;b`. A bare
  `&` came through right. A font's name in quotes (`font-family: &quot;Aptos&quot;`) was cut off in the
  same way. An attribute is now read for what it says and written once, and the checks that keep
  `javascript:` out of a link and `url(` out of a style go by what it says too, so writing them in
  character codes does not get past them. Seen in the saved mail of a live test on 2026-12-28.

- 🐛 **A rewrite of a draft leaves its pictures, charts, Office objects and tables where they are.**
  Until now every AI action in the pane, and `update_draft` in the mail server, cleared the whole
  draft before writing the new text, and whatever you had pasted into it went along without a word.
  Now only the text between those things is written, so nothing writes over them. The AI reads each
  of them as a marker such as `[[picture:1 320x200]]`, with its size in pixels, a table or an
  equation with its text, and its answer can put text above and below a marker, also above a table
  the draft starts with and between two tables that touch, where Word has a hidden line that would
  hide it. A thing the answer leaves out stays, and one it names in another order
  stays where it was, which the pane then says. The pane's AI is told what the markers are, and takes
  one out only by saying so; the pane then names what went, and its status line grows with what it
  has to say instead of ending in three dots. `update_draft` lists what stayed, in `objectsKept`, and
  takes one out only when the new `remove_objects` names it by its marker; a number alone is refused
  where the draft holds more of that kind, because it may have become another one's. A table that an
  earlier `body_html` brought goes when a new body replaces that one, unless somebody has changed its
  text or put a picture in it since; after a restart of the server such a table counts as yours, and
  stays. A picture, drawing or text box that floats beside the text stays as well: it has a marker
  like the others and moves with the line it belongs to. `update_draft` may call such a picture a
  drawing, and knows each by its size as well as its number, because Word gives those of one line
  another order when it saves them. A draft with a table that runs on into the signature is not
  rewritten, nor is one with a floating drawing that Outlook gives no place in the text. The message
  says why, and the pane says it before Claude starts.
  `update_draft` then says that nothing of the call was saved, where any failed edit used to be
  reported as "whether it was applied is unknown", also one that ended before anything was saved.
  When Outlook does not say what the draft holds, nothing is written. The kinds are counted again
  after the write, and a write that lost one is taken back. The advice `update_draft` gives about a
  lost picture no longer says that only an old signature picture can be one. The live tests
  `LiveDraftObjectProbeTests` and `LiveDraftEditTests` hold all of this to Outlook's own compose
  window.

- 🐛 **"Edit selection only" changes the text you selected and nothing else in the draft.**
  It asked the AI for the whole draft with only that part changed, and then wrote the answer over
  the whole draft, so any word the AI changed elsewhere changed with it, and formatting was lost
  from top to bottom. Now the AI is asked for the new text of that part, and only that goes in, in
  its place, also when you typed above it in the meantime. The signature is left alone too: the AI
  used to choose one again after every edit. A selection in one table cell works, and so does text
  selected together with a whole table or a picture, which stays. A selection across cells, in the
  signature or in the quoted mail is refused, and the pane says what to select instead.

- 🐛 **One Ctrl+Z takes back everything an AI edit did to your draft.**
  An edit in the pane was a row of small steps to Outlook, one for the text, one for each paragraph's
  style and a few for the signature's marker: 11 in Outlook's compose window on 2026-12-26, for a
  draft with a picture and a table. Now it is one step, and its undo brings back the text, the
  pictures, the tables and their formatting. When the AI also changes the signature, that is a second
  step, because it comes later; "Select the best signature" is one step as well. And an edit that
  fails halfway, in the pane or in `update_draft`, no longer leaves a draft that is half old and half
  new: it is undone, and the message says that the draft is as it was, or, where Outlook does not
  undo it, that it may be partly changed. T1 `OneUndoStepTests` holds this on a stand-in for Word's
  document, and holds the pane to it.

- 🐛 **A reply begun on a phone or in another mail program keeps the mail it quotes.**
  A new text goes above the marks Outlook puts at your signature and at the quoted mail. A reply you
  started on your phone, in a browser or in another mail program has no such marks, so a new text
  took the place of the quoted mail too, from the AI pane and from `update_draft`; v3.1.0.325 has
  the same fault. Now both refuse it and leave the draft as it was. They know such a reply by the
  marks that Outlook on the web and on a phone, Gmail, Thunderbird and Apple Mail put on the mail
  they quote, and in plain text by lines that begin with ">". Once you changed such a reply in Outlook
  some of those marks are gone, and it goes by the indented block they put the mail in, when the title
  begins like "Re:" or "Fwd:". The pane says so before it asks Claude, and what to do: "Edit selection
  only" still works, or start the reply again with Outlook's own Reply. It puts no signature in such a
  reply either, because that would go below the quoted mail. A reply that shows none of this is not
  known, and there a new text still replaces the quoted mail; a mail you began to forward in Gmail and
  changed in Outlook is one. And a reply from which you took the quoted mail out is refused too when
  its own text has an indented quotation.
  `update_draft` also refuses, and names the part, when the stored draft has a quoted mail or a
  signature that Word's editor shows no mark for. Outlook itself always marked them in the
  measurements of question 223. In a draft you have open a missing mark of Outlook's own refuses
  nothing: there you may have taken the part out yourself.

- 🐛 **A mail is sent as it stands in its open window, and one you are working in is not thrown away.**
  `send` and `discard_draft` never looked at the window you had the draft open in. A correction you
  typed there and did not save was sent or left out, whichever Outlook made of it, without a word
  that the text had changed, and a discard threw the draft away under your hands. v3.1.0.325 works
  the same way, by its code. Now `send` saves the window first, shows the text with your correction
  and says that the window held changes. When you change it again after that, the yes you gave no
  longer counts, and the assistant has to show you the mail once more. When the window cannot be
  saved, nothing is sent and the answer says why. `discard_draft` refuses as long as the window
  holds what is not saved, and tells the assistant to ask you. A draft that is sent or thrown away
  takes its window along.

- 🐛 **A file that cannot be read to its end no longer leaves a half-made draft that nobody hears of.**
  The mail server tried a file by its first byte alone. When another program had locked a part
  further on, Outlook said "Cannot find this file" and could not save the mail any more: the tool
  failed with those words, and the draft it had already saved stayed in Drafts, with its text and
  without a subject, a recipient or the file. Now a file is read to its end first, and one that
  cannot be is refused by name before any draft is made or changed. Seen on Office LTSC 2021 and
  2024 with a file whose far end was locked; v3.1.0.325 has the same code. When Outlook fails at
  another point, after the draft was saved for the first time, the error names that draft by its
  entryId too. An assistant that repeats a change whose files are on the draft already is told to
  leave them out, so that none is attached twice.

- 🐛 **Changing a draft you have open no longer closes its window.**
  `update_draft` wrote the new text in the window you had open and then closed it, and opened another
  one only when the assistant asked to show the draft. When that window was Outlook's last, Outlook
  ended with it, and the answer still said that the draft was shown: 5 of 5 on Office LTSC 2024. Now
  the change goes into your window and is saved, and the window stays open and shows it, whether the
  assistant asks to show the draft or not. The recipients, the subject and the attachments change
  there too. The same goes for a reply you are writing in the reading pane, which Outlook puts in
  Drafts by itself: it is changed where it stands and stays there. `displayed` is true only when the
  draft is on the screen afterwards. A minimized window comes up only when the draft is to be shown.
  When a change fails, it is taken back in your window as Ctrl+Z would do it, so what you had typed
  there before it is still there, saved or not. Before, the window was closed then too, and that text
  was gone. The change is taken back in the same way when you typed in that window at the same moment
  and your signature or the quoted mail no longer stands where it stood. What you typed while the
  change was being made goes with it, because Outlook keeps both in one undo step; the assistant is
  told so, and to wait a moment and try again. An earlier change is never taken back with it: each
  change carries a hidden mark of its own, and undoing stops as soon as that is gone. Where Outlook
  does not undo a change, it stays in your window and the error says that it is there. A change can
  also be saved together with what you typed meanwhile, and then the text reads back differently from
  what was asked. Making the same change again would throw away what you typed, so the assistant is
  told that the difference may be yours, to read the draft, and to ask you before it replaces the
  text.

- 🐛 **A search finds what Outlook's own search box finds.**
  A mail you could find in Outlook could stay unfound here. A search word had to be a whole word in
  the subject or the text, unless you put a `*` behind it, so the beginning of a word found nothing,
  and a sender's or a recipient's name found nothing unless it was given as `from` or `to`. The
  maintainer's measure (question 260) is that OutlookAI may not miss a mail Outlook shows, so it now
  asks the Windows index what Outlook's box asks it, read out of the statements the box sends on a
  test machine. Every word is required, in any order, and the words may stand in different places:
  subject, text, sender, recipients, names and text of attachments, categories, a meeting's place.
  The beginning of a word is enough: `invo` finds `invoice`. Another form of the word is not found,
  in the box neither: `invoices` does not find a mail with only `invoice`. Capitals, accents and the
  way a letter is written make no difference. A file name, an e-mail address, a date or a hyphenated
  word is cut at its marks, as the box does it: `report.pdf` asks for `report` and `pdf`. An amount
  such as `1.234,56` stays whole, a name such as `O'Brien` is found with the straight apostrophe and
  with the curly one Word writes, and an emoji asks for nothing. In a German, French or Italian mail
  the part behind an apostrophe is a word by itself too: `école` finds `l'école`. Words in double
  quotes, straight or curly, are a phrase of whole words, which a search could not ask for before:
  it refused the quotes, as it did brackets, slashes and most other marks. `from` and `to` are read
  the same way and take a domain too; `from` also finds who sent a mail on another's behalf, and
  `to` looks in the names and in Bcc too. An address given there finds that address, not another one
  of a person with the same name. Windows cuts the words of a mail by the language of the mail, and
  those of a search by the one it is handed. Outlook hands it the keyboard's, so the box itself
  misses some mails with numbers in them. OutlookAI asks for a word with a digit or a mark in four:
  the system's, the user's, English and Windows' number 0. Together they found every amount, version
  and date in 19 test mails in English, German and Dutch. A search with more words than Windows
  takes in one question, some eighty-five, is refused and says so, where Windows itself answers
  "Catastrophic failure". The check for mail newer than the index reads the same places and matches
  by the same rule. It used to match fragments, in the subject and the text only, so a new mail
  could be found and drop out of the same search once it was indexed, and a search with `to` had no
  such check at all. What Outlook does not give of a new mail is no longer taken for empty: a search
  that does not find the mail waits until the index has it. That goes for somebody Outlook knows by
  name alone too, as it can somebody in Exchange: any word may stand in the address behind the name.
  The check of one folder stopped after 2 seconds; it has the same ten minutes as any other now.
  `to` finds new bounces and receipts, which have no list of recipients. One class, `SearchWords`,
  holds the rule for both. `OR`, `NOT`, a leading minus and prefixes such as `from:` work in
  Outlook's box and not here, so they are refused, with what to do instead: taken as words they gave
  a short list and did not say so. `search_in` is `everywhere` by default; its old name
  `subject_and_body` still works. With `body` it looks in the text of attachments too, and with
  `subject` it gives mails alone.

- 🐛 **OutlookAI Settings says why when it cannot open.**
  The button did nothing then, and nobody was told the reason. It is in a message now, and a program
  that opens the window through the add-in gets it as an error.

- 🐛 **Two equal mails sent within seconds are both found, also when the index has only one yet.**
  A mail read from Outlook was dropped as a duplicate when the index had one with the same subject
  from the same 15 seconds, so an alert sent twice showed once. One mail in the index now stands for
  one mail only, the closest in time.

- 🐛 **A mail dated in the future no longer hides the mail that came in just now.**
  The check for mail that is not in the index yet starts at the newest mail the index has. In
  v3.1.0.325 one mail with a date still to come, in any mailbox, counted as that newest one. The
  check then began in the future, found nothing in any mailbox, and nothing said so. Only mail dated
  up to this moment counts now. Found by reading the code; nobody reported it.

- 🐛 **After Outlook closes, its list of mailboxes is read again from the Outlook that comes next.**
  The server keeps that list and the lists of a shared mailbox's folders for five minutes. When you
  closed Outlook and opened it with another profile within that time, a tool still looked in the
  mailboxes of the first one and did not know those of the second. They are dropped now as soon as
  Outlook ends, or the process that talks to it does. `T1/StoreListAfterOutlookTests` holds it. One of
  its tests was red once on 2026-12-31 because the busy test machine took longer than the second a
  call waits for a list that another one reads; it now sets that wait itself.

- 🐛 **A maximized Outlook window that was minimized comes back maximized.**
  When you were shown a folder or search results while Outlook was minimized, its window came back at
  its smaller size, whatever it was before. Windows itself now puts it back as it stood, which it
  already did for the window of a draft.

- 🐛 **A search or a thread never returns mail of another Outlook profile.**
  Windows keeps one index for all Outlook profiles of a Windows user, and a search over all mail
  asked it without saying which profile. Only mail from the places that belong to the open mailboxes
  counts now, also when another profile has a mailbox of the same name. The number of results asked
  for is filled with this profile's mail.

- 🐛 **A search of one of two mailboxes with the same name reads that one's mail alone.**
  Outlook can show two data files under one name, and v3.1.0.325 took a mailbox by its name. A
  search of one looked in the index of the first it found, and read the new mail of both. A mail
  that was delivered to both and indexed in one of them was taken for the indexed copy and left out
  of a search over everything, without a word. Both parts of a search go by the mailbox's own ID
  now. Tests over a made-up profile with two data files of one name cover each of these; no machine
  with two such files has run it yet.

- 🐛 **A mail read while Outlook goes away ends in an error, never in a mail with empty fields.**
  When Outlook closed or crashed in the middle of `read`, of a thread, of the check for new mail or
  of a draft's preview, the calls that failed counted as fields the mail does not have. The answer had
  no sender, no recipients or no text, and looked whole. The read now ends there and is done once
  more, and when Outlook is still away the answer says so. The other way round, a value Outlook
  refused for lack of rights left one empty field in some readers and ended the whole read in others:
  it now costs its own field and nothing else. A move, an archive or a new folder that failed before
  anything was changed says that nothing was; it said that the outcome was unknown. An archive that ran
  out of time while the mail was read says that the mail was not moved, and one that ran out of time at
  the mailbox's Archive folder adds that Outlook may have made that folder. A mail whose text Outlook
  refuses has `bodyOrigin: "unreadable"`, and its `advice` says that the mail can have text; it was
  given as a mail without text. HTML asked for with `include_html` that Outlook does not give is left
  out, and `advice` says that too, where `bodyHtml` was empty. Behind it, a value and a property of an
  Outlook object each have one reader now, shared by the add-in and the mail server, where every file
  had its own (Q154).

- 🐛 **A mail is not moved into a folder whose place in the mailbox cannot be read.**
  Moving mail into Deleted Items, or into a folder under it, is refused, because that is deleting
  it. To see whether a folder stands there, OutlookAI goes up from it to the top of its mailbox.
  Where Outlook did not give a folder on that way, the answer was "not in Deleted Items" and the
  move went ahead. The answer is "not known" now, and the move is refused, says why, and changes
  nothing. `update_draft` and `discard_draft` refused such a draft already, but said that it was not
  in Drafts; they now say that its folder could not be read (`item_folder_unreadable`). Found by
  reading the code; nobody reported it.

- 🐛 **A mail Outlook refuses to move for lack of rights no longer hides what became of the others.**
  `move_mail` and `archive_mail` move up to 50 mails in one call. Outlook's "access denied" reaches
  the mail server as a kind of error it did not count as a failed call, so one such mail ended the
  whole call: the answer did not say which mails had already moved, nor their new ids. A draft that
  was saved before such a refusal was not named, so `discard_draft` could not reach it, and one
  folder that refused ended the check for new mail in every mailbox. It counts as a failed call now,
  and whatever else goes wrong with one mail of a batch, Outlook's helper program ending included,
  is that mail's own result. That holds from the moment the mail of a search hit is looked for in
  Outlook: a hang or an error there ended the whole call too, and that search took none of the time
  the call has. Read in the code, not seen with a person's mail; v3.1.0.325 has the
  same fault. The tests hold it for both tools, and for two cases that had none: a mail that moved
  while its audit line could not be written is reported as moved and the rest as not attempted.

- 🐛 **A file Outlook refuses to attach is named, and never costs you the file it was to replace.**
  Every file is checked before a draft is touched, and Outlook can still refuse one. `update_draft`
  then removed the old file of that name all the same, so the draft had neither. The old file stays
  now, and `attachmentsKept` names it. The four tools that make a draft left the refused file
  unnamed: only the number of files asked for beside a shorter list of attachments gave it away.
  Such a draft is not what was asked, so it ends in an error now that names the file and the saved
  draft, and the audit log has the number.
  Read in the code, not seen with a person's mail; v3.1.0.325 has the same fault.

- 🐛 **A refused send gives its reason also when the audit log cannot be written.**
  `send` wrote the refusal to the audit log first, and when that line could not be written the
  assistant got an error about the log in place of the reason: a wrong code, a draft that changed, or
  one that was no draft any more. A refusal sends nothing, so its line may now be missing, as it could
  already for the draft tools. A send itself still goes out only when its own line is in the log.

- 🐛 **A draft tool says when its list of the draft's recipients is not complete.**
  When Outlook refuses to give one of a draft's recipients, the answer of the four tools that make a
  draft and of `update_draft` left that person out with no sign of it. It now sets
  `recipientsTruncated`, as `read` does. `send` refuses such a draft (the entry on whole drafts
  below), and its answer to a repeated call, which gives the recipients again, has the sign too.

- 🐛 **A search hit on an attachment whose file name holds a `/` is taken for that attachment.**
  The index's address for an attachment ends in the attachment's file name, and only the part behind
  the last `/` was looked at, so such a hit was read as a folder and led to no mail. Everything
  behind the attachment's own code is its name now. Windows allows no such file name; a mail made by
  another system can carry one. Found by reading the code; v3.1.0.325 has the same fault.

- 🐛 **"Select the best signature" asks before it replaces something of your own in the signature.**
  Word counts what you type right in front of a signature as part of it, and the button replaced all of
  that without a word. Now it looks first. A signature that holds the words and pictures of one of your
  signature files and nothing else is replaced at once, whoever chose it. When it holds anything else,
  such as a line you typed or a picture you pasted, the first press leaves it alone and says so under the
  buttons, before Claude is asked anything, and a second press replaces all of it. The same goes for what
  you add while Claude chooses. v3.1.0.325 replaces it without asking.

- 🐛 **The AI pane says what you can do when something fails, and works better with the keyboard.**
  When Outlook gave the pane no way to the mail's text, or a signature would not go in, the line
  under the buttons showed "Could not access email editor." or an internal code; it now says to
  click in the mail and try again. After you press a button, the keyboard goes to Stop, and back to
  that button when the request is done, unless you went on in the mail; before, it was left on a
  button that was off. The box you type your instruction in has a name for a screen reader. The tip
  of a quick button, which is its whole prompt, is broken into lines and stays for half a minute,
  where it was one line across the screen for five seconds. The copy of the debug log says that it
  worked, and no longer ends in an error window when another program holds the clipboard.

- 🐛 **The AI pane shows an `&` where there is one.**
  A signature named "R&D" was "RD" in the text under the buttons, because Windows takes that sign for a
  shortcut key unless it is told not to. That text and the names of your own quick buttons now show it.
  v3.1.0.325 has the same fault in the text under the buttons.

- 🐛 **An Outlook opened while an update installs gets its AI pane as soon as setup is done.**
  The add-in saw that setup ran, did nothing, and did not look again until Outlook was closed and
  opened once more: no pane by itself, no update check, and no mail server registered. It now looks
  every two seconds and starts up when setup has finished. Another program can open OutlookAI Settings
  meanwhile, as the button in Outlook does. v3.1.0.325 has the same fault. Found by reading the code
  before the release.

- 🐛 **Setup, the uninstaller, a mail server and Outlook no longer get in each other's way.**
  Setup and the uninstaller now take turns: an uninstall that begins while an update installs says so
  and stops, and an update does not start beside an uninstall. The two together could have deleted
  your settings. An update that waited for Outlook to close does not start when you have opened Outlook
  again within two seconds; it then installs the next time you close Outlook. An
  update by itself that finds another setup at work ends quietly, and a setup you start by hand says
  that OutlookAI is being installed already. Before, both showed "Setup has detected that Setup is
  currently running", and the update waited for an answer to that without end. With an AI chat open,
  a setup you start by hand no longer stops at a page that names OutlookAI.McpServer and
  OutlookAI.ComHost and asks whether to close them: it closes those by itself, as it always did.
  Outlook can stay open, and goes on with the version it had until you close it. Nothing said so; the
  page before the Install button does now when Outlook is open, and so does the uninstaller's last
  message. While setup replaces the mail server's files, no AI
  app can start that server, so an update cannot end in a mix of two versions. An uninstall also
  stops the servers that still run, and the download of the .NET runtime. An Outlook that starts
  during an uninstall no longer puts the mail server back in your AI apps. All of this comes from
  reading the code and from trying it on test machines; nobody has reported it.

- 🐛 **An update that stops half-way leaves the version you had, with its mail server.**
  Setup wrote the new files over the old ones, so an update that you cancelled, or that met a file in
  use, ended with files of two versions. It now gives the installed version's folder another name
  before it writes its first file, and that folder goes only when the new version is complete. A
  setup that ends earlier puts it back. Only one that is ended by force while it copies, by a power
  cut for example, still leaves half an OutlookAI. Outlook then opens without it, and nothing says
  so: run the installer again, and OutlookAI is whole, with your settings as they were. The copying
  took 0.6 to 2.3 seconds in fourteen setups on the test machines, everything that can take longer
  comes after it, and Windows waits for setup before it shuts down. An Outlook that you opened in
  that moment showed "There was an error during installation", seen in the rehearsal of this release,
  and Outlook keeps an add-in switched off once it could not load it. Setup now switches OutlookAI
  off itself, three seconds before it begins, and on again with the last file: an Outlook that you
  open in between starts without OutlookAI and asks nothing, and the next one has it. While setup
  writes, the disk holds both versions, about 18 MB each. So setup first looks whether the drive has
  64 MB free, and says so when it has not: a disk that was full half-way made even an update that
  installs by itself ask what to do, and wait for the answer without end. v3.1.0.325 has the same
  faults.

- 🐛 **An update that waited for Outlook to close no longer goes over a newer version.**
  An update is downloaded while Outlook runs and installs itself when Outlook closes, which can be days
  later. It did not look at what was installed by then. When you had installed a newer version yourself
  meanwhile, the older one went over it, until the next Outlook found the newer one again; and when you
  had installed the same version, it was installed once more. It now starts only when it brings a
  newer version than the one that is there. v3.1.0.325 has the same fault, so an update that it has
  waiting can still do this. Found in the practice updates of 2026-12-29.

- 🐛 **An update that a program keeps from installing says so the second time, and what to close.**
  Windows refuses to rename OutlookAI's folder while a program has a file in it open, so setup knows
  that before it has changed anything. An update that installs by itself then ends without a message,
  and is tried again after the next Outlook. When that one is refused too, it says what is in the way
  and waits for Retry or Cancel, as a setup you run yourself does at once. With no answer in five
  minutes it ends as with Cancel, because until then OutlookAI opens no Outlook for an AI app. What is
  in the way can be an AI app that runs as administrator: Windows does not let setup stop the mail
  server of such an app, and setup then says that it is one. Otherwise setup names OutlookAI's folder,
  because a window that shows a folder in it is enough to keep an update out. An open Outlook is not:
  it runs copies of OutlookAI's files from elsewhere. A refused update leaves its installer
  beside OutlookAI's folder, so the next one does not download the same 48 MB again; v3.1.0.325 still
  does.

- 🐛 **What an uninstall finds in use goes the next time you sign in to Windows.**
  Windows does not delete a program that runs, and the uninstaller may not stop the mail server of an
  AI app that runs as administrator. It said that some elements could not be removed and that you
  could remove them by hand, and left them for good. They now go into a folder beside OutlookAI's,
  and Windows deletes that the next time you sign in, without an administrator. The uninstaller says
  so. v3.1.0.325 has the same fault. Found by reading the code.

- 🐛 **An update no longer leaves its 48 MB installer in your temp folder.**
  Every update left the installer it had downloaded in `%TEMP%`, and another one each time Windows was
  shut down before Outlook had been closed. The file is now deleted once the update is installed, and
  a download first deletes what earlier ones left there. v3.1.0.325 leaves its own copy behind; the
  first update after this version takes it away. Seen in the rehearsals of 2026-12-28.

- 🐛 **An update takes away the program files of the versions before it.**
  Each version left a folder of about 1.6 MB under `Application Files` in OutlookAI's own folder, and
  every program file that a later version no longer has stayed too, until OutlookAI was uninstalled.
  Five values in the registry that v3.1.0.325 wrote about its registration in Claude Code, and that
  nothing reads any more, go as well. An uninstall now also takes OutlookAI's own working files: the
  texts of drafts it had handed to Outlook, and its note of the Outlooks it uses.

- 🗑️ **The copy of Claude Code's settings file that v3.1.0.325 kept is deleted.**
  That version wrote its entry into Claude Code's `.claude.json` itself, and each time it did, it kept
  the file it replaced beside it, in your user folder, as `.claude.json.outlookai-backup`. That is a
  full copy, so it can hold keys that were set for other programs, and it stayed for good, also after
  an uninstall. Nothing reads it. Decided by the maintainer on 2026-12-28 (question 289 (a)): the
  update deletes that one file as soon as OutlookAI is registered in Claude Code the new way. If that
  does not work yet, or you switched Claude Code off in OutlookAI Settings, the copy stays until it
  does; one that cannot be deleted is tried again at the next Outlook start. It cannot be brought
  back, so keep a copy of your own first if you want that file.

- 🐛 **Setup stops the running mail servers when your Windows user folder has an apostrophe too.**
  With an apostrophe in the path, as in `O'Brien`, the line that stops them was no valid PowerShell. An
  update then met files in use. PowerShell takes the typographic apostrophes for the same character,
  and with one of those the line that starts an update failed too, so none was ever installed.
  v3.1.0.325 has the same faults. Found by reading the code.

- 🐛 **Setup says for which Windows user it installs OutlookAI.**
  OutlookAI is installed for one Windows user. Run as administrator with the password of another
  account, setup installs it for that account, and said so nowhere: you found no OutlookAI in your
  Outlook. The page before the Install button now names the user. v3.1.0.325 has the same fault.

- 🐛 **Setup tells you that Outlook will ask whether to install OutlookAI, and what to answer.**
  The first Outlook with OutlookAI asks "Publisher cannot be verified. Are you sure you want to install
  this customization?", and the button it marks is "Don't Install". Setup's window closed without a
  word about it, so whoever pressed that button had no AI pane and nothing that said why. The page
  before the Install button now names the question and the answer. So does the message for a certificate
  that setup could not add to the publishers you trust, which said only that installing it had failed:
  Outlook then asks the same question and loads OutlookAI once you choose Install, as measured on a
  clean test machine on 2026-12-29. The messages for a missing VSTO Runtime, for the old certificate
  and for settings that cannot be kept are in plainer words too.

- 🐛 **The update line names the version it brings and says what installs it: closing Outlook.**
  It said "v3.2.0.0 ready - installs on close", with 0 for the last part, and there is no such release;
  and in a pane beside a mail, "on close" reads as closing that mail. It now says "close Outlook to
  install v3.2.0.2100". The window behind "update error" says first that OutlookAI tries again by
  itself, and gives the bare message of the failure after that.

- 🐛 **In the dark theme nothing of OutlookAI glares, and a button that is off can be read.**
  The captions of buttons that are switched off, nearly all of them while Claude works, were almost
  black on dark grey, 1.6 to 1. They are a readable grey now, 3.5 to 1, and in a contrast theme they
  have that theme's own colour for it. The scroll bars, the frame around the instruction box and the
  frames around the groups were white in the dark AI pane, because Windows draws those light unless a
  window asks for its dark parts. OutlookAI asks now, in the pane and in OutlookAI Settings.

- 🐛 **Buttons keep their edges when the screen's scale changes while Outlook is open.**
  Windows then loads its drawing style anew, and what the AI pane and OutlookAI Settings painted at
  that moment came out as bare captions: no button faces, no frames around the groups, no line under
  the instruction box. That stayed until something else had the window painted again. It was seen on a
  test machine in the light look, from 100 to 150 %. Both windows are now painted again as soon as
  Windows says that its style is loaded.

- 🐛 **OutlookAI can be read in a contrast theme of Windows, and its grey text is darker.**
  In a dark contrast theme the AI pane and OutlookAI Settings wrote Windows' own white text on a light
  background of OutlookAI's. In such a theme every colour is now the theme's own, and the buttons
  are plain areas in those colours: on Windows' own, the one with the keyboard showed white text on
  light blue. In the light look the grey of all explanations stood out from its background by 3.76
  to 1 and the links by 4.31 and 3.78, where WCAG 2.1, the standard for readable text, asks for 4.5.
  They are darker now, and `T1/ThemePaletteTests` holds every text to that number, the tabs of
  OutlookAI Settings too. The tabs that are not selected are written in the colour of any other
  text: in grey they looked switched off.

- 🐛 **The AI pane no longer asks for Node.js when Claude Code fails.**
  Only a Claude Code installed with npm needs Node.js, and OutlookAI starts the native program and no
  other, so installing Node.js could never help. The message is gone, with its section in README.md.
  The one about signing in now begins with "You are not signed in to Claude Code" and no longer with
  "not authenticated".

- 🐛 **Letters that a mail or a signature writes as names are read as letters.**
  HTML can write an accent, a quote or a bullet as a name: `caf&eacute;`, `it&rsquo;s`, `&bull;`.
  OutlookAI knew eleven of those names, so the others stayed as they were written: in what `read`
  gives of a mail for which Outlook has no plain text, in the first lines of a signature that has only
  an HTML file, and in the plain-text file made of a signature that an assistant writes in HTML. It now
  reads every name that .NET knows, as the rest of OutlookAI did, and a no-break space is a plain one. A
  name that does not exist stays as it is written. Older mails write a quote, a dash or a euro sign as a
  number from 128 to 159, such as `it&#146;s`. OutlookAI gave a control character for it, which does not
  show, and now gives the letter a browser shows. `manage_signature` finds the text it has to change by
  each of those names and numbers too, where a list of 108 names decided, and also an emoji that the
  file writes as a number.

- 🐛 **A text that OutlookAI cuts short no longer ends in half an emoji.**
  An emoji counts as two characters in .NET, and a cut between the two leaves one that shows as a box
  or a question mark. The AI pane could do so with an error of Claude Code, and the tools with the first
  lines of a signature, a signature too long to give whole, the snippet of a hit, the HTML of a mail and
  each piece of a long mail that `read` gives. One piece of code now makes every such cut and leaves that
  emoji out, as the name of a saved attachment and the user's words in the audit log already did. A long
  mail loses nothing by it: the next piece starts with the emoji that did not fit.

- 🐛 **`list_accounts` no longer calls a data file or a cached mailbox online only.**
  A store the Windows index holds nothing of was listed as `onlineOnly`, which an Online Archive is
  and a data file on this PC never is. A file with only contacts in it got the word, and so did a
  new account whose mailbox Outlook keeps on this PC and Windows Search had not taken in yet.
  `onlineOnly` now means that Outlook reads the store from its server; `locallySearchable` and
  `inLocalIndex` still say that the index holds nothing of it.

- 🐛 **A signature moved below the quoted mail no longer makes a new text replace that mail.**
  OutlookAI took everything above the signature for your draft. When you moved the signature below the
  quoted mail, that was the quoted mail too, and a new text from the AI pane or from `update_draft`
  took its place. v3.1.0.325 has the same fault. A signature that starts below the start of the quoted
  mail now counts as a part of that mail: a new text ends where the quoted mail begins, and a signature
  OutlookAI puts in goes above it and leaves the one below where it is. Read in the code and shown in
  a test on a stand-in for Word's document; not seen in Outlook.

- 🐛 **The AI pane shows an error whole, with what to do about it.**
  The line under the buttons was two lines high and cut the rest off. Somebody who was not signed in to
  Claude Code read "Claude Code is not authenticated." and three dots, and not the command to run, with
  most of the pane empty below it. v3.1.0.325 has the same fault. The line is now as high as its text,
  measured in the way Windows paints it. A test paints the longest errors at 100, 125 and 150 %, in
  panes from 150 to 500 pixels wide, and finds nothing cut off. In a pane dragged narrower than
  about 230 pixels, the heading over the quick buttons is "Quick Actions": its longer form took a
  second line there, under the first row of buttons. A version line that does not fit in such a pane
  ends in three dots, and shows itself whole when you point at it.

- 🐛 **No answer goes into a mail while Outlook asks you something about that mail.**
  When you press Send while Claude still works, and Outlook asks whether the mail may go without a
  subject, the answer could go into the mail under that question. Your "Send anyway" would then have
  sent a text you never read. v3.1.0.325 has the same fault, but there a request ends after 2 minutes;
  now it may take as long as Claude needs. The answer waits until Outlook's window over the mail is
  closed, and the pane says that it is ready and waits. What you typed meanwhile counts, as always, and
  a mail that is sent takes nothing more. The AI's choice of a signature waits in the same way. Found by
  reading the code; not seen in Outlook, nor whether Outlook takes a change to a mail at that moment.

- 🐛 **A new text in a reply to a plain-text mail leaves the quoted mail and your signature in it.**
  Outlook marks where the quoted mail begins, and OutlookAI writes above that mark, in the AI pane
  and in the draft tools. In a reply to or a forward of a plain-text mail Outlook puts no such mark.
  So when there was no signature between your text and the quoted mail, the pane took all of it for
  your draft, and the answer replaced it. v3.1.0.325 has this fault too. The pane now finds the
  quoted mail by the line Outlook puts above it, "-----Original Message-----" in the language of
  your Outlook, with the lines "From:" and "Sent:" under it, and marks it before it reads or writes.
  Claude also gets it as the quoted mail, where it was given as a part of your draft. A mail from
  which you took that line out reads as before. In the pane the fault was read in the code, and its
  repair has not been run in Outlook yet. The mail server finds the quoted mail in the same way when
  `update_draft` gives a draft a new text, where v3.1.0.325 took it away too, by its code. A reply
  or forward that was just made holds nothing but the quoted mail, so there the mail server marks
  all of it, in whatever language. That is a repair of builds since v3.1.0.325, which lost it in new
  drafts as well: 23 of 23 replies to a plain-text mail, read at the test machine's mail server on
  2026-12-28. After the repair all 23 plain-text replies, replies to all and forwards of the next
  run had it. In a reply to a rich-text mail Outlook marks the quoted mail itself, so none was lost
  there. Your signature has no mark in a saved plain-text draft either, and a change by
  `update_draft` took it along: 6 of 6 replies on 2026-12-28. The mail server now knows it by its
  words, which are those of one of your signatures, right above the quoted mail or at the end, and
  keeps it. The AI pane knows it in the same way: in a plain-text draft that was saved, closed and
  opened again it took the signature for a part of your text. A signature of one word is not looked
  for, because your text can end with that word.

- 🐛 **A signature added to an empty mail leaves a line above it for your text.**
  In a new mail from an account without a default signature, "Select the best signature" put the
  signature on the mail's only line. You then typed right in front of it, and Word counted all of that
  as part of the signature: Claude was not given it as your draft, and pressing the button again
  deleted it. v3.1.0.325 has this fault too. Now the signature goes below an empty line. And when your
  text ends the mail with no line under it, the signature starts on a new line, not at the end of
  your last one. The mail server puts signatures in with the same code: a draft it makes without
  text, or a signature it adds to a draft that has none, changes in the same way. A draft with text
  and a signature reads as it did, since its text takes the place of the empty line. Found by reading
  the code. T1 `SignatureAtTheEndTests` shows it on a stand-in for Word's document; in Outlook it has
  not been run yet.

- 🐛 **The pane no longer says Claude Code is not installed when it is.**
  When a request ended without an answer and Claude Code's error output held "not found", "not
  recognized" or "no such file", the pane said "Claude Code CLI is not installed or not on PATH" and how
  to install it. That was never right: OutlookAI starts Claude Code only after it has found it, and does
  not look on PATH. What was missing was something else, such as a program that one of your hooks
  calls. The pane now shows what Claude Code said. A Claude Code that is not there still gets its own
  message, with where OutlookAI looked.

- 🐛 **A finished answer no longer waits 10 seconds for a program Claude Code left running.**
  A program that Claude Code starts, for a hook of yours for example, holds Claude Code's output open
  for as long as it runs. The pane had the answer and still waited up to 10 seconds for the end of that
  output. With a small program in Claude Code's place that answers at once, the answer came after 10.4
  and 10.7 seconds, and Stop did nothing meanwhile. Now the answer goes in as soon as it is there and
  Claude Code has exited, and Stop works while the pane still waits for one. The program itself is left
  running, as before. And where Windows can neither group Claude Code with what it started nor start its
  own `taskkill`, Stop now ends at least Claude Code itself, which went on running until now.

- 🐛 **A line from Claude Code that OutlookAI cannot read no longer ends Outlook.**
  While Claude works, the pane reads what Claude Code prints on a thread where an error that nobody
  catches ends the whole program, and nothing caught one there. A number too large for .NET, such as
  `1e999`, was enough: measured with the pane's code on the .NET Framework and a small program in
  Claude Code's place. Claude Code should never print one, but a hook of yours could. Such a line is
  now kept as text and shown when no answer comes. A failure while the pane shows what Claude is doing
  no longer ends Outlook either. And of what Claude Code writes to its error output the first 65,536
  characters are kept, where all of it was: a program that kept writing took over 300 MB of memory in
  5 seconds, measured the same way. v3.1.0.325 only keeps the lines and does not read them one by one,
  so it does not have the first fault; it does keep them without a limit.

- 🐛 **An answer too long for Claude to finish no longer reaches your draft without its beginning.**
  An answer can be 128,000 tokens long, Claude's thinking included. When the text runs into that limit,
  Claude Code asks for the rest and then hands over only the last piece, marked as a success. The pane
  put that piece in your draft as the whole answer. It now says that the answer came back incomplete
  and leaves the draft as you have it. This takes a very long draft or a very long time of thinking.
  Measured with Claude Code 2.1.358 against a stand-in for the API; v3.1.0.325 reads the same field and
  so has the same fault. When the limit is reached while Claude is still thinking, no text is lost, and
  the answer still goes in.

- 🐛 **A mail is not sent when Outlook does not give the whole draft.**
  OutlookAI read the recipients of a draft one by one and stopped at the first one Outlook refused,
  with no sign of it; the attachments the same. The preview of `send` could then show fewer people
  than the mail would go to, and when the read right before the send stopped at the same one, the
  mail went out, to people nobody had been shown. Now a refused one is passed over, the rest are
  read, and the read says whether it was complete: Outlook's own count against what was read, each
  with a name or an address. A subject or a text that Outlook refused was shown as an empty one, and
  the mail went out in full all the same. `send` now refuses a draft of which the subject, the text,
  a recipient or an attachment did not read, both in the preview and right before the send, also
  when the user had already allowed it, and says which part was missing, that nothing was sent, and
  to call again or look at the draft in Outlook. A draft that has no subject or no text is sent as
  before. `read` gives what it could read and sets `recipientsTruncated` or `attachmentsTruncated`.
  Found by reading the code; it was not seen to happen, and v3.1.0.325 has the same fault. The tests
  use a stand-in for the draft that refuses the count, one in the middle, the subject or the text,
  on every read or only on the second.

- 🐛 **An update whose download failed is tried again at the next check.**
  OutlookAI looks for a new version every ten minutes and remembers which release it read last. When
  the installer then did not arrive, because the network was gone for a moment, say, the next check
  heard that nothing had changed: the error disappeared from the pane, and nothing was tried again
  until Outlook was restarted. A check that fails now forgets the release it read. An installer that
  arrived and was refused, for its signature or its size, is not fetched again every ten minutes.
  v3.1.0.325 has the fault, so an update to this version can still need a restart of Outlook. Found by
  reading the code before the release; a test holds the two places.

- 🐛 **Searches work again once Windows Search runs, also in a chat that began without it.**
  OutlookAI has two ways to ask the Windows Search index, and the first question of a chat decided which
  one it uses. When that question failed, the failure was kept: a chat whose first search came while
  Windows Search was stopped had every later search refused, until the chat was closed and opened again.
  Now the first question that is answered decides, and one that fails decides nothing. v3.1.0.325 has the
  same fault. Found by reading the code: a stopped Windows Search fails every question, as measured on a
  test machine, and a test holds that such a failure is not kept. That first question also had 60 seconds
  for the one way and 30 for the other, whatever the caller allowed, so `outlook_health`, which allows 4,
  could wait 90. Both ways now share the time the caller gives.

- 🐛 **The spare way into the Windows Search index keeps each question's own time limit.**
  When the usual way into the index does not open, OutlookAI asks Windows Search through ADO, an older
  part of Windows. That way was handed the time limit of each question and ignored it, and ADO's own
  30 seconds stood for all of them: a search gave up at half of its 60, and `outlook_health`, which
  allows 4, could wait 30. Each question now carries its own limit there too. Found by reading the
  code; ADO's 30 seconds is what Microsoft documents. A test reads the limit back from ADO, and on
  the build VM, against its own index, a question with a limit of 1 second ended after 1.1.

- 🐛 **An empty or refused answer from Claude no longer empties your draft.**
  An answer without text was written into the mail as it came. It is now an error message and the
  draft stays. A request Claude Code reports as failed also shows Claude Code's own reason, such as
  not being signed in, where the pane said only "Claude Code exited with code 1."

- 🐛 **A draft OutlookAI opens for you stands on a monitor, never only in the taskbar.**
  The maintainer reported it on v3.1.0.325: "I can see it in the taskbar, but the position is
  off-screen. So I always have to do right click move to get it back on screen." Outlook keeps the
  window of a closed mail, hidden, and opens the next mail in it where it stands. To get a draft's
  editor, OutlookAI activated the draft's window, and it first moved every hidden window of Outlook
  to the far corner Windows uses for minimized windows, off every monitor, and moved none of them
  back. So the next draft it showed, an item open_in_outlook opened, or a mail you opened yourself
  could come up in one of those windows: in the taskbar, and on no monitor. On the test machines'
  Office LTSC 2024, with v3.1.0.325's own server, the first draft in an Outlook with no window
  opened there. In an Outlook with its window, once update_draft had revised a draft no window
  showed, that draft opened there when open_in_outlook or update_draft showed it, and so did a mail
  opened in Outlook without OutlookAI (runbook section 4.17). Now OutlookAI moves no window of
  Outlook's off the screen. Every window it opens for you, a draft shown by new_draft, by the reply
  and forward tools or by update_draft, an item opened by open_in_outlook and Outlook's own window
  for goto_folder and show_search_results, is put within reach on a monitor once it shows, at its
  own size. Any window of Outlook's on no monitor, left there by an older version or by a monitor
  since unplugged, is brought back first, to the middle of the main monitor. A minimized window
  stays minimized, and one you placed half off a screen yourself stays where you put it. When
  Windows does not say which windows Outlook had or where one stands, only a window that is surely
  on no monitor is moved. The placing is Windows' own, so it does not depend on the Outlook version,
  but it was measured on Office LTSC 2024 only. The live tests `LiveDraftWindowPlaceTests` read
  every window of Outlook's after each call, hidden ones too, and fail on one that stands on no
  monitor or showed there for a moment.

- 🐛 **Text an agent drafts above a signature has no extra space around it, like text you type.**
  Outlook's compose window gives typed text Word's Normal style, with no space before or after it
  (Q211 (b), measured 2026-11-18). OutlookAI's drafts matched that without a signature, but with one
  the text went into the signature's first paragraph and took its style, "Normal (Web)", with 5 pt
  before and after, and so did the blank line under it: 6 of 6 drafts measured. As decided on the
  maintainer's behalf on 2026-11-30 (Q222 (a)), the text and its blank line now get the document's
  Normal style once they are in, and lose the paragraph formatting they took along; the signature
  keeps its own. Above a signature whose first line is in a font of its own, Courier New 9 pt red,
  the text came out in the Normal style's Aptos 12 pt. The task pane writes its text through the
  same code, so its rewrites above a signature get the same; its live test, which runs only with
  the tested add-in installed, checks the paragraphs it writes but not their style. An HTML body
  keeps the styles Word gives it. The live draft tests check the text's style, font, size and
  spacing against the draft's own Normal style in a new mail, a reply and a forward with a
  signature, a new mail whose signature has its own font, and after a reply's signature is swapped
  or added.

- 🐛 **One mail store Outlook cannot open no longer breaks health, other searches or reading a hit.**
  In 3.1.0.325, a store Outlook could not open - one whose fetch from Outlook's store list answers
  COMException 0x80040111, which from a store means "logon failed", as a shared mailbox does once
  its permission is taken away - failed every search without a store and folder, outlook_health and
  every read or reply on an index search hit, reported on 2026-11-23. Every walk over the store list
  fetched each store unguarded or stopped at the first failure, and the walk that opens a folder by
  its ID answered "no folder has this ID" for a folder in any store after the bad one. Every walk
  now goes through one, Core's `StoreWalker` (decided 2026-11-30, 243 (b)): each store is fetched
  once, one that will not open is passed over under a label - `(store 3, would not open)` - with
  what it answered, and the walk goes on; Outlook going away still leaves the walk, so the session
  is rebuilt as before. A search hit is re-opened in the store it was just found in, by the StoreID
  of its own folder, instead of a second walk that looked its store up again by name (243 (c)). And
  the answers say what happened (243 (d)): outlook_health tells a store that will not open apart
  from Outlook not answering, names it by its position, what it answered in words -
  MAPI_E_LOGON_FAILED, MAPI_E_FAILONEPROVIDER, MAPI_E_NETWORK_ERROR or MAPI_E_NOT_FOUND - and, when
  exactly one store and one account's own mailbox would not open with the same code, that account,
  under `outlook.storesNotOpened`; it says "did not answer within 5s" only for a wait it gave up on,
  where it said so for every failure, and "could not attach" when OutlookAI could not reach Outlook.
  list_accounts lists the store with `openFailure`; a search over everything refuses, names it
  (`notOpened`) and offers to leave it out of searches, while a search of another mailbox answers;
  an unscoped list_folders and find_folder name it in `storesUnopened`; and a store_id, folder ID or
  item nothing has says it may be in that store. A store_id lookup in a server that never listed its
  stores works again, and when no list can be read the refusal says what failed: "Outlook is not
  answering" only when OutlookAI could not reach Outlook, where it said so for every failure. A
  store list with a store that would not open is read again after 30 seconds instead of 5 minutes,
  so a failure that clears stops being reported soon after. The live tests' mailer and the corpus
  tool walk with the same walker: their walks over every store refuse one that will not open, as
  their lookups of one store by name that find nothing always refused. After Outlook restarted on
  2026-11-30 the reporting machine had no such store, so this is proven on stand-ins, never against
  a real store that will not open: T1 `StoreWalkerTests` walks a store list that throws 0x80040111
  at one position, and its controls hold a disconnect leaving the walk;
  `UnopenedStoreReportingTests` holds each answer above through the stand-in session;
  `ComHostProtocolTests` carries every new field across the COM host's wire; and `StoreWalkPinTests`
  holds that no C# walks the store list but the walker. The code that reads the HRESULT out of a
  failed call's few words, which the draft tools' "Outlook went away" check read too, is one
  function now, `ComObjects.HResultOf`, beside the one that writes them.

- 🐛 **A draft tool tells the agent plainly when Outlook went away while it was making the draft.**
  Outlook now and then crashes while a reply or a forward is made (runbook section 4.15), and the
  draft tools said only that the draft could not be created, or that its creation did not complete,
  with an error code an agent cannot read. When the call failed because Outlook's process ended
  under it - one of the disconnect errors, or the detached reference left when Outlook's objects are
  let go of after it ends - the message now opens with "Outlook went away (it crashed or was closed)
  while the draft was being made", keeps the error code, still says whether a draft may have been
  saved and where, and sends the agent to outlook_health first. The message of a draft whose session
  had already been let go opens with the same sentence. A failure of an Outlook that is still
  running keeps its old wording. Telling the agent was decided on the maintainer's behalf on
  2026-11-30 (Q234 (b)). The wording is the chat's, decided on 2026-12-15 under his rule: a failed
  call cannot tell a crash from a close, the sentence is true of both, and the agent's next step is
  the same either way.

- 🐛 **A search of a shared mailbox's folder whose name holds `/` looks in that folder.**
  A delegate or shared mailbox's search index files every folder under its own name, without the
  folders above it, so OutlookAI narrows a search of one of its folders by that name. It took the
  name from the folder's path, after the path's last `/`, and trimmed spaces and `/` off the path's
  ends: for a folder named `2024/25` it searched a folder named `25`, another folder or none, and a
  name ending with a space lost the space. The folder ID gives the folder's names, and the walk of
  the mailbox's folders now reads every folder's names beside its path, so the whole name is used,
  and a folder whose path merely starts like another's is no longer taken for one of its
  subfolders. Carried over from the October follow-up on folder names (branch
  `q99-name-encoding-followup`). Not measured on Exchange, where such mailboxes live: it applies to
  them what the indexed test machine measured for a mail file's folders, that the index keeps every
  name whole (runbook section 8 items 26 and 30). T1 `FolderScopeResolverTests`,
  `FolderWalkReportingTests` and `ComHostProtocolTests` pin it.

- 🐛 **The AI Assistant button on a compose window shows whether its pane is open.**
  It never showed as pressed. Office asks the add-in whether to draw the button pressed each time it
  refreshes a window's ribbon, and the add-in looked the window's pane up with the window as Office
  names it, a value it types `dynamic`, which made the lookup run as Outlook ran. Its result was then
  read through a class the VSTO runtime keeps to itself, which such a lookup cannot see into, and the
  answer failed
  instead: on every refresh of the ribbon of a compose window with the pane, about once for each
  window a draft was shown in and twice for each one typed into, 446 and 820 times in two ten-minute
  loops of stream K2's trace of Outlook on 2026-11-20. Every release since 2026-06-01 has had it, and
  it is not what crashed Outlook on the test machines. The lookup is bound when the add-in is built
  now, for the button's state and for its click, and nothing else in the add-in hands such a value
  on. T1 `RibbonCallbackBindingTests` holds the source to it, and `T2/LivePaneTests` reads the button
  pressed while the pane shows and not pressed once the button has hidden it, through two new calls
  on the add-in's automation object, `IsAIAssistantPressed` and `ToggleAIAssistant`, which call the
  ribbon's own code as Office does.

- 🐛 **Text like `&# 65;` in a mail or signature is read as written, as a browser shows it.**
  The add-in's reader of the values in `~/.claude.json` parsed a `\u` escape's four characters with
  .NET's hex number parsing, which allows spaces around the digits, so `\u 41 ` read as `A`, though
  JSON has no such escape. OutlookAI's reader of HTML as text, which gives a mail's body and a
  signature's text, parsed a numeric entity's digits the same way, and a decimal one's with a sign
  allowed too, so `&# 65;`, `&#+65;` and `&#x 41;` each read as `A`, where a browser shows them as
  written. Both read hexadecimal digits through Core's `Hex` now, and a decimal entity's digits as
  the ten digits alone, as the check in front of every write to a project's `.mcp.json` always read
  an escape; anything else keeps each reader's fallback, the text as it stands. The code-sharing
  refactor's hex stage found them, and T1 theories pin both.

- 🐛 **The task pane finds a Claude Code installed while Outlook runs, without a restart.**
  The pane remembered that Claude Code was missing when Outlook started, and every request then
  failed with "not found" until Outlook was restarted, however soon Claude Code was installed. It
  remembers no such error any more: each request starts Claude Code afresh, so the first one after
  the installation works, and the message about a missing Claude Code ends with "Then try again."
  where it said "Then restart Outlook." Found while building the live pane test (Q168 (b)), whose
  stand-in for the CLI arrives after the test machine's Outlook has started.

- 🐛 **Another user's Outlook on the same computer is no longer taken for yours.**
  OutlookAI counted every OUTLOOK.EXE on the computer. With someone else signed in to it, by fast
  user switching or on a terminal server, their Outlook, whose windows are on another desktop,
  looked like yours still starting, and health reported their process as yours. Only an OUTLOOK.EXE
  in your own Windows session counts now: in the checks before a mailbox is opened, in health, in
  the watch for Outlook exiting and in the count of its windows. Decided on 2026-11-18.

- 🐛 **A retry after Outlook went away attaches to Outlook and never starts it again.**
  When Outlook went away under a call, the mail server rebuilt its connection and ran the call once
  more, and that connection could start Outlook. On 2026-11-15 it started Outlook 67 ms after the
  hung one was ended, for a request abandoned twelve minutes before. The rebuild now only attaches,
  and only a call that reads is run again; with no Outlook running it fails with the disconnect that
  ended it, and the next request starts Outlook if it is still wanted (Q179 (c), Q150 (a)). A call
  that ends that way is reported plainly, also when the mail server had let go of the session first,
  which would have read "Cannot access a disposed object" and nothing else: the agent gets the
  `ComFailure` error, the advice for the call that was interrupted, and whether it may have changed
  anything. Decided on 2026-11-18.

- 🐛 **OutlookAI's hidden window is no longer left behind, keeping Outlook running.**
  The hidden window that keeps an Outlook with no window running while agents draft was closed only
  by the session that had started Outlook. So it was left behind by a session that connected while
  another was starting Outlook, or whose process was killed, and a window left behind kept Outlook
  running past Application.Quit() and past closing a window opened over it (measured 2026-10-03);
  and a starter that ended first closed it under the others. Every session now joins a list kept in
  a file under the OutlookAI folder and changed only under a shared lock: Outlook has one such
  window, recorded by its window handle and shared by every session; the last session to end closes
  it, whoever made it; a session that hears Outlook quit closes it, so your exit wins for every
  session; and a session whose process died is dropped by the next one, which takes its window over.
  Only a recorded window that is still hidden is ever closed. `outlook_health` lists the sessions
  attached to Outlook, whether OutlookAI started it, the hidden window and who made it, and what
  will end Outlook, and calls a window that no session holds any more a problem, with File > Exit as
  the way out. Whether OutlookAI started it is the start record's answer, the same note the start
  block reads: the list keeps none of its own, so the two blocks cannot disagree, also when the
  starting connection hung in its settle wait or its logon, before it joined the list. That note now
  names the process whose connection started Outlook besides its server, which marks that session's
  row. Decided on 2026-10-11 (Q118 (a)) and on 2026-11-30 (227 (c)).

- 🐛 **A reply's or forward's text and signature sit above the quoted message, not under its line.**
  `Reply()` and `Forward()` leave two empty paragraphs above the quoted message's header block for
  the new text, and the block's first paragraph carries the separator line as its top border.
  OutlookAI put the signature, and then the text, at the start of that bordered paragraph, so Word
  laid them out under the line, inside the header block: all 12 replies and forwards Q149 measured
  on 2026-11-17, the first paragraph in Times New Roman. By its code, v3.1.0.325 did this where it
  placed the signature itself: one named for an account that has none set for replies. An account's
  own signature was put in by Outlook, above the block. As decided (Q209 (a)), the text and the
  signature now go into the empty paragraphs above the block, and the last of them stays as the
  blank line before it; with text right above the block, an empty paragraph is split off it first,
  and with a table there one is put behind the table. Text of yours that runs on into the block,
  because the line between the two was taken out, becomes a paragraph of its own again. A revision
  of such a draft replaces only what is above the block. Nothing is written into the quoted message
  any more, so the marker that bounds it no longer swallows the new text either.

- 🐛 **A move names a folder whose name holds `/`, `\` or `%` the way list_folders does.**
  `move_mail` and `archive_mail` printed the folders an item left and went to as Outlook writes them,
  with those three characters coded: a move into the folder `a/b` that `create_folder` had just made
  answered `Parent/a%2Fb`, while `list_folders` and `find_folder` show `Parent/a/b`. Outlook codes
  only those three and codes `%` itself, so undoing them is exact (measured on the indexed test
  machine, runbook section 8 item 28), and a move now prints a folder as those two do.

- 🐛 **A search of one folder whose name ends with a space finds that folder's mail in the index.**
  Outlook allows such a name and the index keeps the space, in the folder's address and in its path,
  but OutlookAI trimmed it, so a search of that folder alone found nothing in the index. The space
  is kept now, and a folder whose name ends with one is narrowed through its parent, the one way the
  index matches it. Measured on the indexed test machine in the follow-up to the folder-name work
  of October (branch `q99-name-encoding-followup`), carried over here.

- 🐛 **A search never takes the stale copy the index keeps of a rebuilt mailbox for the mailbox.**
  After an Exchange offline file (.ost) is rebuilt, Windows Search keeps the old copy of the mailbox
  beside the new one, under the same name and with the same folders; measured on the Exchange test
  machine in November. A search of one mailbox took the first of the two, which could be the copy
  that no longer changes, and a search of every mailbox read both and said nothing. Now the copy
  with the mailbox's own name and number is searched and the other left out, also for what it holds
  of a shared mailbox, and the search names it (`index.storeCopiesLeftOut`). A data file's leftover
  from an earlier path and another Outlook profile's store of the same name are left out the same
  way. Where neither copy is the mailbox's own, the search is refused, with what helps.
  `outlook_health` lists such copies with their store (`storeCopies`). Decided 2026-11-18.

- 🐛 **Mail in a folder with a namesake beside it opens, and a search of it finds that folder's mail alone.**
  Two folders of the same name can sit side by side, as Exchange's two top-level "Conversation
  Action Settings" folders do on the Exchange test machine, and the search index keeps one path for
  both, so a search of one through the index returned the other's mail too. A search now goes by
  Outlook's own list of the folder and gives that folder's mail alone; `scope.pathShared` says that
  there is such a namesake; `find_folder` lists both folders, each with its own ID, and says they
  share a path. Opening a search result from such a folder (read, thread, save_attachment,
  open_in_outlook) looked for it in the first folder of that name only, so mail in the second could
  not be opened. When the first does not hold it, every other folder at the path is tried now, read
  by its own name, which also finds a folder whose name holds `/`. Decided 2026-11-18.

- 🐛 **A draft written without Word's editor no longer advises that opening a window fixes it for good.**
  The advice said opening any Outlook window makes the full compose path available again. Measured
  on Office LTSC 2021 (D48), the editor came back with a window and was lost again when that window
  closed. It now says a window helps only while it stays open, and points at outlook_health and at
  composeSurfaceError, which carries Outlook's own error code: the words NoWordEditor and
  ActivateFailed are followed by a colon, the failure's type and its HRESULT - in the answer, in the
  audit line and in update_draft's compose_surface_unavailable refusal - where the bare word made
  every refusal look the same. The audit line's composeSurface says wordEditorPromoted when Outlook
  had no window on screen and its editor had to be promoted, and wordEditor otherwise.

- 🐛 **Signatures are read from and written to the folder Outlook uses.**
  Outlook records the folder it keeps signatures in, which an Outlook in another language can name in
  that language and an administrator can move. OutlookAI always used %APPDATA%\Microsoft\Signatures
  instead, in the mail server, in the add-in's signature button and in a test, so on such a computer
  it found no signatures and wrote new ones where Outlook never looks. All three now read the folder
  Outlook records, each time they need it.

- 🐛 **Changing a signature keeps its pictures and its other versions.**
  An update deleted the signature's picture folder and rebuilt its RTF version from the plain text,
  so editing a signature Outlook had made with a logo lost the logo, and Rich Text mail lost its
  formatting. An update now touches only the files it is asked to change and converts nothing from
  one version to another. Because Outlook puts the HTML version in HTML mail, the RTF version in
  Rich Text mail and the text version in plain-text mail, an update that replaces a version whole
  must send every version the signature has, and one that leaves a version out is refused with the
  missing ones named (Q205 (d), decided by the maintainer 2026-11-18). The test machines'
  `Set-AccountSignature.ps1` takes an RTF body beside the HTML one for the same reason: run again on
  a signature it made, it has to send all three.

- 🐛 **Writing a new draft, reply or forward no longer crashes Outlook now and then.**
  OutlookAI wrote each draft in a hidden compose window opened on the item Outlook had just created,
  and closed that window when it was done. Closing it crashed Outlook, inside Outlook itself, about
  once in every 40 drafts written back to back, and in two of fourteen runs of the draft tests on
  the test machines. OutlookAI now saves the new item first, opens it again as a saved draft and
  writes into that, the way it already revised existing drafts, which never crashed. 2,400 drafts
  written back to back on the two test machines then ran without one crash. Outlook adds an
  account's default signature only in the window that crashed, so OutlookAI now adds it itself: the
  signature the account is set to use for new messages, or for replies and forwards, in the profile
  Outlook is running - the settings list_signatures shows. It finds them by the account's email
  address and, for an Exchange account added under another of its addresses, by the name Outlook
  shows it under; a draft whose account cannot be found says so. A signature you name for the draft
  takes its place. One that cannot be put in leaves the draft with no signature, where the account's
  default used to stay: the answer says so and how to retry, and the tool descriptions say the same.

- 🐛 **The mail server no longer uses CPU when files change in a Claude Code project folder.**
  Claude Code starts its own copy of the server for every session, in the session's project folder,
  and each copy watched that folder and everything under it for a settings file the server never
  reads. Every file created, changed or deleted there cost each copy some CPU, and every renamed
  folder a walk of everything in it: on the maintainer's machine one copy used up to 0.9 of a core
  and 3,000 to 4,900 CPU-seconds, and all of them together 2.39 cores in a two-minute trace while
  the machine lagged. The server now keeps to its own folder and watches no file at all. Creating,
  changing and deleting 1,000 files and renaming a 1,000-file folder ten times cost the old server
  3.5 to 4.0 CPU-seconds and costs the new one nothing Windows can measure. The tests now start the
  server in a scratch folder the way Claude Code does, and fail if file activity there costs it
  CPU. A session already running keeps its old server until OutlookAI is updated and the session
  is restarted.

- 📝 **The draft tools' descriptions say which drafts the tools can reach.**
  `update_draft` can revise any unsent draft in a Drafts folder, including one you wrote yourself,
  and a draft it revised can then be discarded by the same session. The descriptions used to say
  OutlookAI could only ever change or delete drafts it had made itself.

- 🐛 **Outlook tuning no longer stops halfway where Outlook runs without administrator rights.**
  That is how almost everyone runs it. Five of the Cached Mode settings OutlookAI kept applied were
  Outlook *policy* settings, which Windows lets you read but only an administrator change, and the
  first of them stopped the whole run: the Cached Mode and mailbox-size settings after it were never
  applied, and the mail server's health report said the tuning had never run. OutlookAI now writes
  those settings as your own instead, and a setting Windows refuses for any reason is skipped while
  everything else is applied, the run is always recorded, and the health report names what was
  refused.

- 🐛 **OutlookAI releases the Outlook objects it adds as soon as it has added them.**
  They are a column it adds to one of Outlook's tables while it searches, and a bookmark it places
  in a draft while it writes. They used to be left for .NET's garbage collector, which releases them
  at a moment nobody chooses: after the table or the draft they belong to has already gone, inside
  Outlook. The project's own mailbox checks did the same with the attachments they add and the
  folder collections they count. Found while chasing Outlook crashes on a test machine.

- 🐛 **On Office LTSC 2024, showing you a folder no longer reuses OutlookAI's invisible window.**
  The same goes for search results. That invisible window is the one OutlookAI keeps open so that
  Outlook stays running for it. Asked for a new window on the same folder - your Inbox - Office 2024
  hands that invisible window back instead of making a new one, so OutlookAI showed it, and closing
  it took away what kept Outlook running. OutlookAI now always opens a window of its own and moves
  it to the folder you asked for. Closing it still ends Outlook when OutlookAI had started Outlook
  itself: Office 2024 treats closing its last window as quitting, and OutlookAI lets it quit - as it
  must, or your own Exit could not close an Outlook that OutlookAI started - and starts it again,
  without a window, the next time it needs it. Measured on a test machine with Office LTSC 2024; on
  Office builds that make a new window every time, nothing changes.

- 🐛 **Discarding a draft in a .pst data file reports the id of the draft it just moved to Deleted Items.**
  In a local data file, such as a POP3 account's, it used to report no id, or the id of an older
  discarded draft with the same subject. A data file keeps a message's id when the message is
  deleted, and OutlookAI only looked for a new one, as an Exchange mailbox hands out; on any mailbox
  that is not Exchange it now first checks whether the old id opens in Deleted Items.

- 🐛 **A search of one folder finds its mail when the folder's name contains `%`, `*`, `?` or `\`.**
  Until now it found nothing in the Windows search index (Q99 finding). Windows writes those
  characters - and `/` - as codes in the index's address for a folder, so a folder called `50% off`
  is filed as `50%25 off`, and OutlookAI looked for the name as written: the index answered nothing,
  and only the last few days' mail came back. OutlookAI now spells folder names the way the index
  does, measured on a test machine for all five characters. Results from such folders now also show
  the folder's real name instead of the coded one, open directly, and are no longer listed twice
  when the index and OutlookAI's check of recent mail both find them. A folder whose name contains
  `/` is searched by its ID like any other, since tools name folders by ID (Q131-Q135), and a `/`
  inside its name is coded on its own, so it is never read as two folders.

- 🐛 **The audit log no longer loses lines when two sessions write at once, and it cannot be garbled.**
  Every session runs its own copy of the mail server, and when two of them added a line at the same
  instant, one line could overwrite the other without any error - measured, two copies writing 3,000
  lines each at once kept 5,883 of the 6,000. Every line is now added in one write that Windows
  itself places at the end of the file, so no copy can overwrite another's line, even one that
  cannot wait its turn; the copies still take turns, so the log stays in time order. Each line also
  records which process wrote it, that writer's own line number and a checksum, and reading the log
  back reports any line that was damaged and any line missing by those numbers, instead of answering
  as if the log were complete. A line left unfinished by a crash no longer swallows the next one,
  and outlook_health counts how often this server had to write without waiting its turn.

- 🐛 **A default signature lands on the right account, and is read back before success is reported.**
  OutlookAI used to put it on the wrong entry of the Outlook profile and tell you it had worked.
  Outlook names a POP3 or IMAP account's data file after its email address by default, and making a
  signature the default for that address could write it onto the data file instead of the account:
  the account was left with no default signature, yet both the tool's answer and the signature list
  reported it as set, because the list looked at that same wrong entry. It was found on a test
  machine whose account had a name of its own. A default is now written only onto the mail account
  whose address matches exactly - never a data file or address book, whatever it is called - it is
  refused rather than guessed when no account or more than one has that address, and it is read back
  from that account before success is reported. The signature list now shows each account's own
  defaults, including accounts whose name in Outlook is not their address, which it used to leave
  out. A default an earlier version put on a data file is left where it is; setting the default
  again puts it on the account.

- 🐛 **OutlookAI no longer adds folders you never asked for to a POP3, IMAP or .pst mailbox.**
  Finding out where such a mailbox keeps its Archive folder, and checking that it was the right
  folder, asked Outlook for the mailbox's standard folders in a way that makes Outlook create any
  that are missing: measured on a POP3 test mailbox, one lookup added an "Archive" folder and a
  "Junk Email" folder to a mailbox that had neither - and every search asked for Junk Email the same
  way. Looking things up now never creates anything: OutlookAI first checks the mailbox's own record
  of which standard folders it has, and a folder that is not there is reported as not there. It
  reads that record in every place Outlook keeps it, as measured on a test machine. The Archive
  folder Outlook makes in such a mailbox stands in a place that is not in Microsoft's documentation,
  read only on mailboxes that are not Exchange, and the Drafts folder it makes when you reply to a
  message in a data file with no Inbox stands only in that data file's hidden top folder. So the
  folder your mail was just archived into is found, and a draft saved in such a data file can be
  discarded or revised. Archiving mail is the one action that may still create the Archive folder,
  because you asked for mail to be moved into it, and it now tells you when it did instead of
  promising that nothing is ever created. That folder has its line in the audit log, as one made
  with `create_folder` has, and without that line no mail is moved. Checking that a message is still
  a draft before revising or discarding it, and that a move is not into Deleted Items or the Outbox,
  now looks those folders up the same way; if such a check cannot be made, on any kind of mailbox,
  the change is refused and says why - a move used to go ahead unchecked. Microsoft 365 and Exchange
  mailboxes, which always have these folders, otherwise work exactly as before.

- 🐛 **The check for new mail keeps the newest 200 mails per folder.**
  It kept an ARBITRARY 200 instead, on every account, for every user, since the feature shipped.
  When a folder holds more just-arrived mail than one pass reads, the check keeps 200 of it, and
  those have to be the newest, because the older ones are the likeliest to be in the index already.
  A mail that is in neither makes the search refuse. The check asked Outlook to sort the folder by
  date first, in a form Outlook does not accept for sorting, and the refusal was ignored - so the
  sort never happened and the 200 kept were whatever order the folder came back in. Measured against
  a real mailbox across five accounts: the accepted form sorts on all five and puts today's mail
  first, while the shipped form was refused on all five and started at mail years old. Both forms
  are still tried, the accepted one first, and a folder Outlook would not sort is counted
  (`sweep.sortRefusedFolders`). A Sent Items folder is sorted by when mail was SENT: mail you sent
  was never received, so its copy may carry no delivery time at all, and sorted by that it would be
  the first thing the limit dropped.

- 🐛 **A failure message no longer says nothing happened when something may have.**
  Every message this product produces about a failure was checked - all thirty-one of them - and
  sixteen were claiming, or implying, that your mail was untouched when the code could not know
  that. The pattern was always the same: a sentence written for the checks that run BEFORE anything
  is changed had been attached to the catch-all that runs after everything. So a draft revision
  interrupted half-way said "Nothing was changed or deleted", a discard that failed during the
  delete said "Nothing was changed", and a move that failed said "retry". Each of those now says
  what is actually known, and says what to do about it - look in Deleted Items, look in Drafts, find
  the item before moving it again. After a move that Outlook answers with an error, OutlookAI looks
  for the mail itself: when it is still in its folder the answer says that nothing was moved and that
  the same call can be sent again, and when it is in the target folder it says that the mail was
  moved. Only a mail seen in neither leaves that unknown. This holds for `move_mail`, `archive_mail`
  and the repair that moves unreadable mail aside. It came up on a test machine, where Outlook
  refused one move of 121. A discard that failed while Outlook was still reading the draft
  and its folder says the draft was NOT deleted; only a failure during the delete itself says the
  outcome is unknown. The discard tool's description says so too, where it used to promise that a
  discard never silently does nothing.

- 🐛 **A failed draft creation no longer leaves a draft nothing can clean up.**
  Creating a draft saves it and then does several more things to it - closing the editor, filing it
  in Drafts, opening it on screen - and if any of those failed you were told the draft could not be
  created, while the draft itself sat in your mailbox. Worse, the assistant never learned its
  identity, so the one tool that could have thrown it away was structurally unable to reach it. The
  identity is now recorded the moment the draft exists, the failure message names it, and discarding
  it works. A failure that came before Outlook was given anything to save - the Drafts folder would
  not open, or Outlook would not make the draft, the reply or the forward - says that no draft was
  created and that retrying cannot leave a second one.

- 🐛 **A failed attachment save names the file it left behind.**
  If saving an attachment failed part-way, a partial file was left on disk at a name you were never
  told - the name is chosen by the server and gets a numeric suffix when it clashes. The failure now
  names the exact path. Separately, a save that COMPLETED could be reported as a failure because
  reading the finished file's size failed; measuring the file is no longer allowed to fail the save.

- 🐛 **A failed "show me this mail" says it may have shown the mail anyway.**
  Opening a mail in Outlook is the last step of the sequence, so a failure reported over it can
  arrive after the window opened and the mail was marked read. The same applies to navigating to a
  folder or driving Outlook's search box: the window may have moved even though the call failed.

- 🐛 **An aborted send says it has changed the draft.**
  When sending is stopped because the account could not be verified, nothing is sent - that was and
  remains true - but the attempt writes the sending account onto the draft first and does not put it
  back. The message now says so, instead of implying the draft is as you left it.

- 🐛 **A signature change that fails says what it did and where the backup is.**
  Every signature update or delete copies the whole signature aside first, and if that copy fails
  the operation is abandoned with your signatures untouched - that part was already true. What it
  did not say is that the backup folder itself may already have been created and partly filled. It
  is now named in the message when one exists, so there is nothing to discover later.
  A change can also stop after the backup, half-way through the signature's files, when Outlook or
  another program holds one of them. The answer was then the bare message of Windows: not which files
  were new already, nor that there was a backup, and the audit log had no line for it. It now names
  the files that are done, those that are not and the backup, and the audit log records it. Deleting
  a signature also takes it away as the default of every account that had it. When one account's
  could not be taken away, the answer named none of the others either; it now names both.

- 🐛 **Deleting a signature takes its pictures along on an Office in any language.**
  Word names the folder with a signature's pictures in the language of Office: `Work_files` in
  English, `Work-Dateien` in German, `Work_bestanden` in Dutch. OutlookAI knew only the English name.
  On any other Office a delete left the pictures behind, and the backup made before a change did not
  hold them. The folder is now found by what the signature itself says, in its HTML and in the list of
  files Word keeps in the folder, so no list of languages has to be kept up to date. A folder with a
  name of its own, such as one somebody made for the pictures of several signatures, stays.

- 🐛 **A signature with a long name, or one that ends in a dot, can be changed and deleted.**
  A signature called "Work B.V." stood in OutlookAI's list, and every change of it was refused with
  "name must not end with a dot". A name of more than 128 characters was refused in the same way.
  Both limits now hold only for a signature OutlookAI makes.

- 🐛 **Revising a draft is safe to retry when Outlook is interrupted.**
  Editing a draft is not one instruction to Outlook but about twenty in a row, and when Outlook went
  away part-way through, the draft could be left half-changed while the answer said that nothing had
  been changed. The worst of that was real loss: replacing an attachment removed the old file and
  then added the new one, so an interruption between the two took your file off the draft and put
  nothing back. The new file now goes on first, so the worst that can be left is a duplicate, which
  you can see and undo. And the request is written down before anything is touched, so repeating the
  identical call FINISHES it instead of doing it again: a file already attached is not attached
  twice, a file already removed stays removed, and the draft's place in its conversation is put back
  from what was recorded and not from what the interrupted attempt left behind. The failure message
  says that the outcome is unknown and that the same call will finish it, and the audit log gets a
  line that says so.

- 🐛 **A draft no longer hides recipients that could not be looked up.**
  When more than 20 of the addresses on a draft fail to resolve, only the first 20 were listed and
  nothing said the list had been cut - so an assistant told "these 20 addresses did not resolve" out
  of 27 reported a complete-looking list, and the seven it never saw were never raised with you.
  Every one of them stays on the draft and fails on send. The answer now says how many really
  failed, that the list was cut, and how to see the rest.

- 🐛 **An account Outlook cannot name no longer vanishes from the folder list and the new-mail check.**
  If Outlook refuses to report an account's display name - a damaged profile entry, a data file that
  will not open cleanly - that account used to vanish: its whole folder tree was missing from the
  folder listing with nothing saying so, and the check for new mail abandoned it, so recent mail
  sitting in it was invisible to every search. It is now listed and searched under a clearly marked
  placeholder like `(unnamed store 2)`, `list_folders` says how many accounts are in that state
  (`storesUnnamed`), and `list_accounts` gives its store ID, which narrows a search to it like any
  other account's.

- 🐛 **The folder listing says when it is not the whole tree, and names each folder it could not open.**
  Walking the folders stops at built-in safety limits (10,000 folders, 64 levels deep) and the
  answer used to report itself as complete anyway, because "is there more" was worked out from the
  already-shortened list. It now reports that the listing is short, and that paging cannot reach the
  rest - list one account at a time instead. v3.1.0.325 also left out a folder Outlook did not open,
  with everything below it, and never said so; an Outlook that went away during the walk gave a tree
  with less in it. `list_folders` and `find_folder` now name each such folder with Outlook's reason
  in `foldersNotRead`, a mailbox whose top folder does not open and a folder too deep to read
  included, and an Outlook that went away is an error. Where a folder was not read, a `find_folder`
  that finds nothing no longer points to `create_folder`. A search's refusal over folders that were
  not all read names them too. A mail in a shared mailbox's subfolder that is not found while
  folders did not open is no longer called gone: the answer says that this is not known. Behind it,
  seven walks over Outlook's folders, each with its own idea of a failure, are one (Q154), held by
  T1 `FolderWalkTests`.

- 🐛 **A failed read, reply, open, save, send or archive is not tried again in every other account.**
  Only a mail that genuinely was not found where the assistant looked is now searched for elsewhere.
  Three of those retries were not free: a mail Outlook refused to display could open a window in
  every account before the call reported failure, a failed attachment save could write a file per
  account, and a failed reply, forward or draft from a mail could leave a stray draft in each one
  that the assistant never learned about.

- 🐛 **Mail searches no longer lose bounce messages, read receipts and meeting requests.**
  Which of those you got back used to depend on which engine answered your search - the index could
  not see meeting requests, and the check for brand-new mail returned all of them - so the same
  search gave different answers at different times and nothing said so. Both now return everything:
  "did my mail bounce?" is answerable, and a meeting request found today no longer disappears once
  it is indexed. Appointments, contacts and tasks can be among the results as well. One with no date
  never takes a place from one that has a date, so a big calendar cannot push mail out of a list
  sorted newest first: when that cannot be ruled out, the search asks the index again for the dated
  mail. The rows the index keeps for the folders themselves are left out. What a search returns can
  be opened too: read, thread and the other tools that open a search hit matched it to its item by
  the time it was received, which an appointment or a task in the results does not have. The index
  gives such an item its creation time, so that is what it is matched on now, to the second. Where two
  with one title and one size were made in the same second, as the holidays of a calendar can be,
  neither is taken, and the answer names them both.

- 🐛 **Asking for the folders of an account that does not exist says the account was not found.**
  A typo in the name used to get an empty folder list. `list_folders` takes the account's ID now
  (`store_id`): an ID no account of the profile has is refused with the accounts you do have, and a
  name is refused too.

- 🐛 **Editing or discarding a draft outside your main account no longer fails with a raw error code.**
  The recovery that was supposed to look in your other accounts never ran.

- 🐛 **The check for new mail uses the right dates on a PC that writes the day before the month.**
  OutlookAI gave Outlook its dates month first, and Outlook reads a date the way Windows is set to
  write one. Where that is day first, a date with a day of 12 or lower was read with day and month
  swapped, unless the two numbers are the same, as on 8 August. What Windows Search has indexed was
  always asked for with the right dates; two parts of `search` were not. The check for mail that is
  not indexed yet starts at the newest indexed mail. When the day of that date is higher than its
  month, as from 2 to 12 January, the start lay in the future: the check found nothing, reported
  every folder as looked in, and nothing said that new mail could be missing. When the day is lower
  than the month it read months too far back and kept any 200 mails of a folder, so the newest could
  be missing there too. The full scan (`exhaustive`), which is gone now, returned mail of other
  dates: asked for 1-5 August it gave some 160 mails received between January and June and not one from
  August, while 13-15 August was right. Dates are now written year first, which no regional setting
  can misread, and the same limits return exactly the mail inside them.

- 🐛 **The sidebar reads the Office colour theme from the right Office version.**
  It used to read the wrong one on machines that have had more than one Office installed. It also
  falls back to the Windows light/dark setting when Office has no colour theme set.

- 🐛 **The AI sees everyone a mail is addressed to when it picks a signature.**
  It was previously told only about the first 20 recipients, with nothing to say the list had been
  cut, so it could pick a signature for the wrong audience.

- 🐛 **The update line's "checked 4 minutes ago" stays right after a clock change.**
  The update line measured elapsed time against the wall clock, so putting the clock back, a
  daylight-saving change or a time sync could make it read as hours ago or freeze at "just now".

- 🐛 **The writing sidebar grows with its contents at 125% and 150% display scaling.**
  It stayed 280 pixels wide at those scalings while its contents grew.

- 🐛 **Update downloads and setup no longer hang on a stalled connection.**
  A stalled download now gives up and says so. It used to leave the version line on "downloading"
  and to stop every later check for the rest of the session. Setup also no longer hangs indefinitely
  when Windows or a download server stops responding.

- 🐛 **The mail-search instructions reach your AI assistant in full.**
  The guidance the search tool sends was 3,360 characters long and Claude Code takes 2,048, so the
  rest was silently cut - losing, among other things, the rule that tells the assistant to warn you
  when search results are incomplete. It now fits, with the detail moved onto the individual search
  options, where it arrives in full.

- 🐛 **Mail tools no longer hang forever when Outlook stops responding.**
  If Outlook got into a state where it accepted requests but never replied, every mail tool -
  search, read, drafts, and even the health check meant to diagnose it - would wait silently until
  your AI assistant gave up half an hour later, and the server stayed stuck that way until it was
  restarted. Outlook is now driven from a separate helper process that the server can restart, so a
  stuck Outlook produces a clear error naming what happened instead of silence, and the very next
  request starts from a clean slate. The health check reports within about five seconds then: it
  says plainly that Outlook did not answer, and still gives you everything that does not depend on
  Outlook. A search refuses while Outlook is unavailable, and says why. A request cut off this way
  says what it may have done: one that only reads can simply be asked again, and one that changes
  mail may already have taken effect, so its answer says to check first. A request whose caller has
  given up is ended at its time limit all the same, so a call stuck inside Outlook cannot keep the
  helper from the next one (Q179 (b)). When the app cancels a call, a call that only reads ends
  there, and so does any call Outlook does not have yet, which then never happens; a `send`
  cancelled that early is written down as not sent. A change Outlook already has is waited for to
  its answer or its time limit, so that a draft made that way still has its line in the audit log
  and can be discarded. A cancel while the helper is still starting lets the start finish for the
  next call. A chat that closes while Outlook is at work on a change has the server stay up to 10
  seconds for it, so that the change is logged; the tests cancel a new draft, a reply and a forward
  half way, and close the server while a draft is made and while one hangs. When your session ends,
  the helper is asked to leave and gets two seconds to let go of Outlook before it is ended.

- 🐛 **Mail tool failures are reported as real errors.**
  Mail tools that fail now mark the response as an error rather than returning a normal-looking
  result that merely contained an error message inside it. Assistants that did not know OutlookAI's
  particular convention could previously mistake a failure for a successful answer.

- 🐛 **The server no longer restarts Outlook repeatedly in the background.**
  The server could previously start Outlook again moments after a previous copy began shutting down,
  which appears to be what left Outlook stuck and unresponsive in the first place. It now waits
  before starting Outlook again.

- 🐛 **OutlookAI no longer leaves stray mail server processes behind.**
  A mail server now shuts down with the program that started it instead of staying in the
  background: 18 had built up on one machine, one of them stuck holding Outlook open. The helper
  process it drives Outlook through ends with it.

- 🐛 **A snippet length you asked for is no longer shortened silently.**
  Asking for more context than the limit allows gave you the limit's worth with no mention of it, so
  a snippet that had been cut read like a whole one - and judging a mail irrelevant from it is a
  decision made on text nobody said was truncated. Both directions are now reported.

- 🐛 **Setting the PC's clock back no longer makes the mail server keep old answers for longer.**
  It keeps some of what it read for a short time: the list of mailboxes and their folders for five
  minutes, the text of a mail for fifteen, and in v3.1.0.325 the check for new mail for ten seconds.
  Until now it took their age from the computer's own clock, so a time sync that set that clock back
  made them live longer by as much. The code a send preview gives, good for two minutes then, had
  the same fault; it has no time limit at all since Q257 (2026-12-21). These ages are measured now
  with a clock that only moves forward. How long ago Outlook started is still read from Windows'
  clock.

- ✅ **The live tests no longer make Outlook crash now and then as it closes.**
  It crashed four times from 2026-12-29 to 2026-12-31, as a long run of tests closed it. The fault is
  Outlook's own. It counts its open windows, and when a mail that had both an Office object and a chart
  put into it closes, it often counts that window off twice, 34 of 80 times. After two such mails it
  does not throw away its last mail window in time, and it crashes when OutlookAI or another program
  had the text of a mail shown in that window. A person's Outlook can crash in that way too. Nothing
  was lost by it, and OutlookAI does nothing against it. Three live tests put both into one mail. They
  now put one of the two into a mail, and such a mail was counted off twice once in 72 times. The
  runbook, section 4.15, has the cause, how to bring the crash on within a minute, and what would keep
  it away.

- ✅ **A live test no longer takes a mail that is just being sent for a wrong number of mails.**
  While mails come and go it holds the number of mails per folder that a search goes by against
  Outlook's own, asked right before and right after. A sent mail stood in the Outbox for 25 to 170 ms
  on a test machine, and one round of the test takes 140 to 400. So Outlook could say 0 both times and
  the mailbox, rightly, 1 in between, and the test failed. For seven mails that was measured closely:
  the mailbox's number changed with Outlook's every time. While mail is sent only fewer mails in the
  Outbox than Outlook says count as wrong. A search never compares the Outbox. Every other folder is
  held to Outlook's exact number, as before.

- ✅ **Windows no longer restarts the Exchange test machine in the middle of a test run.**
  It is the one test machine with internet. On 2026-12-30 Windows installed its monthly update there under a whole
  live run and restarted the machine 42 minutes into the tests, so the run gave no result. The policy set for this,
  `NoAutoRebootWithLoggedOnUsers`, does not hold on Windows 11: the restart came 14 minutes after Windows' active
  hours had ended. The runner now pauses Windows' own updates first of all, by Windows' own pause, for 35 days from
  every run, and stops when Windows does not say that it is paused. In 91 minutes under it, with updates waiting, the
  machine got Defender's and the Store's updates, none of Windows' own and no restart; the same time without the pause
  was not measured to the end. The summary's `updates` line says from the machine's event log whether anything of
  Windows' own was installed during the run or restarted it, and when the next update is due. Updates go in in one
  moment, on purpose: `-UpdateWindows` installs all that Windows would install by itself, with a restart after each
  round until nothing is left, pauses again, and lets the same run show that Outlook, both accounts, the search index
  and Office's licence are as they were before its checkpoint is taken. That was done on 2026-12-30: the checkpoint is
  `CP-12-WINDOWS-UPDATED`. Windows stays at 25H2 there, by its documented policy, because it offered 26H2 as an
  automatic update and everything measured on this machine was measured on 25H2; security updates keep coming (runbook
  section 4.23).

- ✅ **On the Exchange test machine the tests search a mailbox that Outlook keeps whole.**
  Since a search refuses a mailbox of which Outlook keeps only part on the PC, about twenty tests failed there: the
  test account's "Download email for the past" is one year. That setting may be changed there only when it is undone
  afterwards. So the runner sets it to All while Outlook is closed, for the length of a run, checks that every other
  account's setting is as it was, and puts the one year back on every way out of the run, or restores the checkpoint
  when that fails. No later run and no checkpoint finds it changed. The summary's `period` line says what was done.
  And a run that is cut off keeps what its tests had written until then: the runner fetches it before the machine is
  put to rest. Of the six tests that were still red in the whole run after that, on 2026-12-30, four had met a search
  that was held back once, because mail a test had just deleted here was still on the mail server; the tests send such
  a call again now, as its answer says. A fifth wants a mail server that this machine does not have, and reads what can
  be read without one. The sixth is a move that Outlook refused once with an error of its own, `0x80040119`, and did not
  refuse in 120 tries after that: the answer to such a move says where the mail is now. In a later run Outlook put a folder
  back that a test had renamed, moved and deleted within seconds; that test deletes it once more before it makes a new one.

- ✅ **A test machine can be built from nothing by the steps in the testbed's own documents.**
  On 2026-12-30 an agent that knew none of it followed them, from an empty disk to a guest with a
  20,000-mail store on which `LiveDraftTests` passes, 6 of 6. It took 1 h 51 min, and where the
  documents fell short they are put right: how Office gets onto a guest without internet (its
  install files come in on a disc image; those of the guests' own Office LTSC 2024 were missing, so
  this guest got LTSC 2021; they are staged now, and install from their disc in 4 min), that a new
  guest runs no script file until told to, which profile has to be the default when the identity
  account is added, where the VSTO runtime is, and the size of the machine. Steps that no longer
  exist are gone: accounts made by hand in Outlook's windows, another mail server's check, a network
  for the install. New is how to build a machine under a name of its own beside the ones in use.
  `Set-OfficeFirstRunSuppressed.ps1` now also turns AutoArchive off by Office's own policy: the
  runbook asked for that and no step did it, and mail that Outlook archives by itself reads as lost
  to the count that guards every live run. The guests in use carry no such setting and rest on
  Outlook's own default, which is off.

- ✅ **A run on the build VM keeps its verdict when a finished test still holds its log.**
  The script on the build VM read each step's log with `ReadAllText`, which refuses a file that a
  process still has open to write, and what a test run started can outlive it by a moment. On
  2026-12-29 that ended a run whose 237 tests had all passed as "not tested", without a result file.
  The log is now opened so that another process may keep writing to it, as the run's own log already
  was, and the script's self-test reads a file that is held open.

- ✅ **The test-mail tool says it moved the folders it made to Deleted Items, not that they are gone.**
  `corpus-teardown` printed `folders removed 2`. In a data file, deleting a folder only moves it to
  Deleted Items, so the two folders were still there, empty. The line now ends with `folders moved to
  Deleted Items 2`, and a T1 test holds it. The folders stay: a guest's test mailbox is rebuilt only for
  a new frozen checkpoint, and no test sees them.

- 📝 **README.md says what leaves your PC, and its steps and links are right again.**
  Read as somebody who has never seen OutlookAI. New: which texts go to Claude and when, where to
  begin, that Windows may warn about the installer and what to choose then, and that OutlookAI is
  not tested on the classic Outlook of a Microsoft 365 subscription. Put right: the pane opens by
  itself beside a mail and the button in the ribbon hides it, where the steps said that the button
  opens it; the Settings button is on Outlook's Home tab; the box that lets the AI apps work without
  asking was missing from the list of what the AI apps tab holds; and the link to the licence of the
  project OutlookAI began from led nowhere.

- ✅ **A live test that waits for a mail it sent says where the mail is when it stays away.**
  On 2026-12-28 one test of 161 on the Exchange test machine ended because the mail it had sent itself was
  not in the Inbox after 180 seconds; the next run of that test alone passed. Whether Outlook had not sent
  it or the mail server was late could not be told: the test's own clean-up had taken the mail away. The
  wait now prints how long a mail took. After 180 seconds on a machine whose mail goes over the internet it
  prints which folder holds the mail, asks Outlook to deliver again and waits on, ten minutes in all; and
  when that time runs out too, the test's message names the folder.

- ✅ **The Exchange test machine gets its network back by itself before a sign-in or a test run.**
  On 2026-12-28 both its mail accounts stood disconnected, which looked like a lapsed sign-in. There was
  no network: Hyper-V had taken another range of addresses when the PC restarted two days before, and the
  machine, saved to disk all that time, woke with its old address. Asking for a new one got no answer in
  two minutes; restarting its network adapter gave one in 6 seconds, and both accounts connected with
  nothing typed. The sign-in script and the check before every live run now look at the network first,
  restart the adapter once when Microsoft 365 is out of reach, and say so when that does not help. A live
  run that waited for this machine behind another one also reads again which earlier runs left mail to
  clear up, so it knows of the run it waited for.

- ✅ **The tests that count Outlook's visible windows leave out tooltips and their shadows.**
  The live tests compare how many windows a person can see before and after a draft is composed
  without a window, and the step with which they close Outlook's hidden Explorers refuses while
  there is one. Both counted a tooltip, and the drop shadow Windows draws under it, as a window. A
  tooltip comes up where the pointer rests and can stay after its window has closed: on the test
  machines, where nobody moves the pointer, one of Outlook's and its shadow stood on screen through
  the headless tests, which counted 1 to 3 windows in two of eleven runs on 2026-11-18 and failed.
  The count now leaves out the windows of comctl32's tooltip class, `tooltips_class32`, of WinForms'
  copy of it, which the add-in's pane uses, and of `SysShadow`, through one check in Core,
  `NativeWindows.IsTooltipOrItsShadow`, and one read of a window's class,
  `NativeWindows.ClassNameOf`, which the live tests' window listing uses too. That listing now also
  names the tooltips the count skipped. T1 tests pin the classes. Decided on the maintainer's behalf
  on 2026-11-30 (Q230 (a)). On `OutlookAI-Indexed` on 2026-12-15, with the add-in built from the
  change, the draft, signature, headless and pane tests passed twice, 53 of 53 each. With the pane
  test's pointer moved away, as it stays, no tooltip came up. With that move taken out for one run,
  Outlook's tooltip, 94 by 18 pixels at 500,402, and its shadow stood on screen after the pane test
  and came up again during the second headless test, which counted 1 window before and after and
  named the two it had left out.

- ✅ **The live test that closes Outlook passes when Outlook quits a moment early or late.**
  It closes Outlook's last window, checks that OutlookAI lets go of Outlook by itself, and that the
  next call starts it again. Whether Outlook had stayed was read from the list of running programs 3
  seconds after the close. On a busy host on 2026-12-26 Outlook had said it quit and was still
  ending, so the test took it for one that stays, asked it something, which started a new Outlook,
  and then waited 45 seconds for that one to go. The test now waits up to 15 seconds for Outlook's
  own word and then for that program to end. Closing the window can also make Outlook quit just
  before the test releases the hidden window that keeps it running: on 2026-11-18, on the Exchange
  test machine, the mail server had already let go of that session and the test failed on it. It now
  accepts every shape the mail server itself counts as that disconnect. The product did what it
  should.

- ✅ **A live test that restarts Outlook no longer keeps that test machine's next run from starting.**
  Run 20261216-112226 on the Exchange test machine stopped at staging, exit 3: the swap that puts a
  run's tests in place could not rename the last run's copy of the source ("Access to the path
  'C:\OutlookAI-Q5\src' is denied"). The run before it had restarted Outlook twice through
  `LiveOutlookRestart.StartWindowed`, which started OUTLOOK.EXE through the shell and named no
  folder to start in, so Outlook ran in the test host's current folder: the test assembly's folder,
  under src, where vstest starts the test host. The Exchange machine keeps the Outlook a run leaves
  into its next run, and the swap lets it stand, but Windows renames no folder that holds a
  process's current folder. Run 20261216-123844 reproduced it at the commit before: afterwards
  OUTLOOK.EXE and Office's ai.exe were both running in that folder. The restart now starts Outlook
  in OUTLOOK.EXE's own folder, and a T1 test pins it. After run 20261216-125736 the restarted
  Outlook ran in Office's folder, and the full tier carried forward from it, run 20261216-131207,
  swapped its tests in with that Outlook still running and passed 136 of 136. The compiler server,
  suspected first, was not it: a look between runs found it in the SDK's own folder and no process
  with a current folder under the guest's root, and it reads the references it caches into memory,
  holding none of the tree's files open. All the same, no build on a guest starts it any more:
  `UseSharedCompilation=false` stands beside `MSBUILDDISABLENODEREUSE` in the SDK's check, which
  builds the suite at staging, and in the scripts of an ordinary run and a hunt, and the runner's
  self-test pins all three. Before, a look found the server still running six minutes after a run's
  staging build; a minute after run 20261216-133525's, none was. Stream K2, the coordinator's
  follow-up of 2026-12-16.

- ✅ **The test of a search in one folder passes when the test mailbox's Inbox is empty.**
  `LiveFolderScopeTests.AFolderIdNoFolderHas_IsRefused_NotAnsweredAsAnEmptyResult` ends with a
  search of a real folder, the hub's Inbox, for a word no mail holds. It also checked that the
  answer said nothing of a folder without entries in the index, and on the Exchange machine the
  hub's Inbox was empty: run 20261216-112655 failed there, its one failure in 136 tests. A search of
  an empty folder answers now like any other, so the test asks for no more than an answer without
  hits.

- ✅ **The Exchange test machine's sign-in script finds an Outlook that has only just started.**
  Run 20261216-122146 stopped before its tests, exit 3: for two minutes the preflight's Verify step,
  in `Testbed/guest/Connect-ExchangeAccount.ps1`, found no Outlook to attach to, while the Outlook
  the runner had just started was up and answering. The step asked the Running Object Table alone,
  and Office enters that table only once its window has lost the focus (Microsoft KB 238610). A look
  at the machine found no Outlook in the table and another window in front, and `GetActiveObject`
  gave MK_E_UNAVAILABLE (0x800401E3) three times. The step now attaches through
  `Connect-RunningOutlook` from `ScriptHelpers.ps1`, which the guest scripts share: the table first,
  then Outlook's class factory while an OUTLOOK.EXE runs in the session, starting none. Its account
  line says which way it attached, and the sign-in script's `-SelfTest` pins the step to the shared
  helper. Run 20261216-133525 met the same start, an Outlook the runner had just started, and
  attached to it through the class factory for both accounts; run 20261216-131207 did so for one, to
  the Outlook a test had left running. The same script's AddAccount step, which asks the running
  Outlook for its Add Account dialog, asked the table alone too, in its own process and in the
  hidden one that gives the command. Both now attach through the shared helper; the hidden process
  is handed its text, as the Signatures dialog's helper process already was, and
  `Get-RunningOutlookAttachText` in `ScriptHelpers.ps1` now writes that text for both. When that
  hidden process ends with an exit code other than 0 before the dialog opens, the step now reports
  the code, 3 when it found no Outlook, where it said the command had been given. The `-SelfTest`
  pins the step and the text. No run has taken that step since, because it signs in to the tenant
  and adds an account. Stream K2, met while proving the coordinator's follow-up of 2026-12-16; the
  AddAccount step on the coordinator's word the same day.

- ✅ **The live tests read a draft's layout without activating its window, which could crash Outlook.**
  Re-opening the product's drafts and promoting their inspectors - parked off screen, activated,
  hidden - is the step the mso40uiwin32client.dll crash on the test machines needs: a loop doing that
  and nothing else crashed Outlook on its 121st draft (runbook section 4.15), and the typed-text
  tests, the reply and forward layout checks and the HTML parity tests did it between the product's
  drafts. Their two readers, `Q149Editor.ReadLookOf` and `LiveOutlookTestMailer.ReadDraftLook`, now
  read the editor directly, the inspector never activated, as the product's direct route reads one
  in a windowed Outlook. The promotions that stay say why beside them: the readers of Outlook's own
  signature engine, which were measured through promoted windows; the crash hunt's; the windowless
  cells that measure the promotion itself; and one new test,
  `LiveDraftTests.ReplyDraft_ReadThroughThePromotion_LooksAsItDoesReadDirectly`, which reads one of
  the product's replies both ways and wants the same paragraphs, so the promotion stays exercised.
  T1 `DraftReadPromotionTests` holds the two readers to the direct read and every other promotion in
  the live tests to that list. Decided by the coordinator on 2026-11-20. On 2026-12-15 Outlook
  crashed the same way in a suite run in which, as far as its records show, nothing was promoted
  (runbook section 4.15), so the promotion set the crash off in the hunts but may not be needed for it.

- ✅ **A test machine's lease is never taken or released while its holder still has it.**
  `Testbed/host/Set-TestbedLease.ps1` wrote over whatever lease was there, and its `-Release`
  deleted whatever lease was there, so a person who leased a machine a run was using took it from
  the run without a word, and a live-tier run then stopped at its next renewal, which found the lease
  somebody else's; the load investigation of 2026-11-20 found it. The script now refuses both, and
  says whose lease it is, which script and process took it and until when. It still takes or
  releases a lease that has expired, one with the caller's own `-Reason`, which is how the runners
  tell their own lease, and one whose process has ended - a stopped run, a host that restarted -
  judged as the queue's tickets are, by the process id and the second it started. Every script that
  releases a lease now gives the `-Reason` it took it with. The runners judge a lease the same way,
  through one function, `Get-LeaseDecision` in `Testbed/guest/ScriptHelpers.ps1`: a lease whose
  process has ended no longer holds the live-tier runs, the build runs, the trust-removal probe or the
  clone maker off until it expires, so a host restart leaves no run waiting out a dead run's lease. A
  lease taken by hand, from a prompt, has no process that lasts as long as its holder, so only its
  expiry or a release with its `-Reason` ends it; a lease written before this change is judged by
  its process alone. By hand, the read and the write are one step under the lease's claim, as the
  runners' are. The script's `-SelfTest` holds each case on a scratch directory with two hidden helper
  processes and checks that every release a script makes gives its `-Reason`; the runners' and the
  probe's self-tests pin how they judge a dead holder's lease. On this workstation a lease for a
  machine that does not exist was refused, taken over and released as above under both PowerShells.

- ✅ **A build-machine run cut off by a host restart gets a line in runs.log from the next run.**
  The restart of 2026-11-18 at 20:34 stopped run `20261118-203146-3ca41927bf3c` and its janitor
  together, and left its start line in `runs.log` with no end and its owner file naming a process
  that was gone. A run that takes a build machine's lock now reads the owner file the run before it
  left: when that run's process has ended and `runs.log` holds no end line for it, it writes a
  `gone` line for it - not an end line, so a janitor still watching that run puts the machine back
  as before. A queued run and a janitor waiting for a lock no longer name such a run as its holder,
  and say "another run". Owner files record the second their process started, as queue tickets do,
  so a process id Windows has given to another process since does not pass for the run. The build
  runner's `-SelfTest` pins the line, the names, and the run's and the janitor's owner files.

- ✅ **The test machines' speed measurement names its mailbox by ID, as the mail server requires.**
  `Testbed/guest/Invoke-GuestMeasure.ps1` still passed the store's display name, which `list_folders`
  refuses since stores and folders became addressed by ID, so its folder inventory measured a
  refusal. It now looks the store up through `list_accounts`, by its display name, and passes
  `store_id`. A name that matches no store, or more than one, is written down. Its two full scans went
  with the search mode they measured.

- ✅ **Two test runs or package checks started in the same second get a folder each.**
  A run's folder is named for the second it started, its commit and the kind of machine it ran on,
  and the live runner, the build-machine runner and the trust-removal probe each made it with
  `New-Item -Force`, which hands a second run the first one's folder without a word. Stream K2 had
  two runs on the indexed machines start at 12:14:18 on 2026-11-18: they wrote one log, one run's
  `git worktree add` failed, and the other's build failed when the first deleted the tree. All three
  runners now claim the folder through `New-RunDirectory` in `Testbed/guest/ScriptHelpers.ps1`,
  which makes it under a name nobody else uses and renames it to the run's name, a rename that fails
  when the name is taken; a taken name gets a number on the end, 2 and up, until one is free. The
  run goes by that name from then on: its build tree, its folder on the guest, its lease, its queue
  ticket and its summary, and the build-machine runner's janitor accepts it. The build-machine
  runner's self-test pins the helper, two processes racing to claim one name 25 times each among its
  checks, and each runner's self-test that it claims its folder this way before anything is named
  after the run. `Tools/Switch-AddInBuild.ps1`, which names its build folder and the dev build it
  puts in Outlook the same way, claims both with the same helper: two builds of one commit started
  in the same second get a folder each, and a dev build's folder that another run made first refuses
  the second, where it used to be copied into. `Tools/Test-VulnerablePackages.ps1`, the release's
  check for NuGet packages with a known vulnerability, claims its output folder the same way unless
  a release names one.

- ✅ **The check before a run on the Exchange test machine says when Outlook refused an old .ost file.**
  On 2026-11-18 the preflight stopped two live runs on the Exchange test machine: the real mailbox was
  no longer signed in, it said, and it asked for `-Mode Reauth`, which then found no sign-in page to
  answer. The machine had been restored to a checkpoint outside the runner with its .ost files left in
  place, and at Outlook's next start Office raised "Outlook is using an old copy of your Outlook data
  file (.ost)" (OAlerts event 300). From then on Outlook held that mailbox disconnected
  (ExchangeConnectionMode 400), and the Windows AAD log held no token error at all. The preflight now
  reads Office's alerts since the running Outlook started, and for an account at 400 after that alert
  it says `OLD-OST` and names the remedy instead: the live runner's `-Checkpoint` path, or
  `guest/Reset-OutlookOfflineStore.ps1`, each of which sets both .ost files aside. Its `-SelfTest` pins
  the decision with that day's alert text and no real address. `Testbed/README.md` says a restore
  outside the runner must set both .ost files aside as well: a restored .ost is older than the
  server, and Outlook refuses it.

- ✅ **The build machine's run summaries never print a duration as "1 m 60 s"; seconds round down.**
  `Testbed/host/Invoke-TestsOnBuildVm.ps1` rounded the seconds of a duration to the nearest whole
  one after taking the minutes, so 119.6 s read "1 m 60 s" in `summary.txt`, the run log and the
  history line; under a minute it rounded too, so 59.6 s read "60 s". The live-tier runner's copy of
  the same function rounded down. One copy is left, in `Testbed/guest/ScriptHelpers.ps1` with the
  other helpers the scripts share, rounding down at every step, and both runners use it; the
  build-VM runner's self-test now pins 59.6 s and 119.6 s.

- ✅ **On a busy host the test machines give Outlook 20 minutes to open, and say why when it does not.**
  Eight live runs on the two indexed test machines stopped on 2026-11-18, between 03:49 and 05:16
  host time, because Outlook had not shown its window within the 10 minutes
  `Testbed/guest/Start-OutlookUnelevated.ps1` gave it. Outlook there took 94 to 585 s on 2026-11-17
  and 125 s at 02:50 that night; in that window the host's processors were saturated, the unindexed
  machines' Outlook took 13 to 45 s instead of 6, and copying a run in took 6 to 12 minutes instead
  of under 3. The starter waits 20 minutes now, and when the time runs out it records Outlook's
  processor time, how much of it fell in the last minute, and its visible windows, so a slow start
  can be told from one a dialog blocks. Its `-SelfTest` pins the default, the report and that no
  wait reads the wall clock.

- ✅ **The test machines' waits run on a stopwatch, so a guest clock that moves cannot end them early.**
  Twice a live suite was taken for finished while it still ran: on the unindexed test machine, whose
  clock is frozen, `Testbed/guest/Register-InteractiveTask.ps1` reported "No exit.txt after 7200 s"
  40 min 17 s into one run and "after 9000 s" 34 min 50 s into another, because it read its deadline
  off the guest's wall clock and that clock had moved ahead. Windows does that on a frozen machine
  about an hour after its boot, as was measured on 2026-11-20 (section 4.5c of
  `Docs/live-tier-on-the-vm.md`). That wait, and every wait in `Start-OutlookUnelevated.ps1`,
  measure elapsed time with a stopwatch now.

- ✅ **A test machine's .NET check no longer fails a working SDK because it could not read an exit code.**
  `Testbed/guest/Install-DotnetSdk.ps1 -Verify` stopped two live runs on the indexed test machines
  on 2026-11-18 with "dotnet --list-sdks exited " and an empty code, while the SDK it wanted was
  listed on the next line. `Start-Process` keeps no handle to the process it starts, and reading
  `.Handle` straight away narrows that gap without closing it: on a busy host, dotnet had already
  gone. Each check passes on exit 0, or now on an unread code when its own output proves the step
  (the SDK listed, the probe's sentinel printed, the tests counted) and says so in its log. An
  unread code without that proof still fails, and the message reads `(unread)` instead of nothing.
  Keeping the handle instead would have meant reading dotnet's output through pipes, which a build
  server that inherits one holds open after dotnet exits.

- ✅ **Test runs that wait for a test machine no longer ask Hyper-V every few seconds.**
  Every queued run asked Hyper-V about every machine it could use every 5 seconds, through the WMI
  calls `Get-VM` makes, and read the host's free memory through WMI as well. On the night of
  2026-11-18, with eighteen runners alive and at most eight of them running, the maintainer's PC
  lagged, and a trace of 15 seconds counted 32 WMI calls a second, 91 % of them Hyper-V's. A run
  that waits now takes a ticket in a queue of files and tries only the machines no earlier run
  wants, first come first served, where a newer run could take a machine before an older one. It
  tells a free machine from its lock and lease files and the host's memory from Windows'
  `GlobalMemoryStatusEx`, asks Hyper-V once, before it waits, which of its machines exist, and
  sleeps until a lock, a lease or a ticket changes, or 30 seconds pass. A running run reads its
  machine's state and heartbeat with one narrow query each, by the machine's id, instead of `Get-VM`
  and `Get-VMIntegrationService` (4 and 23 WMI calls), and asks its machine how far it got every 15
  seconds instead of every 3. A live run makes all its own calls into the guest over one PowerShell
  Direct session instead of one each, and the idle-saver reads the leases first and asks Hyper-V
  about the rest in one query. Measured on the same host that morning, a run waiting the old way
  cost about 0.43 of a logical processor: 0.34 in WmiPrvSE, nearly all of it the memory read, and
  0.08 in vmms and the WMI service, which answer Hyper-V's calls. A run waiting the new way costs
  nothing measurable, and a trace of 15 seconds found no WMI call from it, where each of four queued
  runs on the old runner made 30 to 34. A ticket that another run deletes while the queue is being
  read stops nothing: the queue lists file names alone, counts a file it cannot read as gone, and
  deletes through one helper that never throws, because PowerShell's Remove-Item throws for a file
  that goes between its own look and its delete, whatever -ErrorAction says. That had ended a queued
  run as not tested; on a scratch queue whose tickets came and went it threw in 183 of 600 turns
  under PowerShell 7.7 and in 150 of 600 under 5.1, and since then in none. A run whose own ticket
  has gone writes it again, and a write that cannot be made at that moment waits for the next turn.
  The self-tests pin each of these cases and a queue whose tickets come and go while 100 turns read
  it.

- ✅ **A test machine that is running is saved before a checkpoint is restored over it.**
  Both runners restored a checkpoint over a test machine in whatever state it was, and at the end of a
  run it is running. In another session's runs that night, a guest restored that way stayed out of
  PowerShell Direct's reach for six minutes, where one saved first and then restored answered in
  seconds. The build-VM runner and the live-tier runner now save a running or paused machine first.

- ✅ **The Exchange test machine makes drafts and mail again, so its write tests run there again.**
  Its Office LTSC 2024 was never activated, and past its 30-day grace Outlook there refused to create
  any item through its object model: on 2026-11-17, 41 of 87 tests failed at their first draft or mail
  while every test that only reads passed, and the runner was narrowed to the tests that write nothing.
  On 2026-11-18, as the maintainer decided (206 (a)), the grace was reset once with Office's own
  `OSPPREARM.EXE`: the licence went from notifications to 30 days of grace, and its re-arms left from
  three to two. A draft test then made and removed its draft at the first try, Outlook started without
  Office's activation wizard, and the runner gives the machine its whole read-and-write selection again.
  Its first whole run made every item it tried to: 95 of 106 tests passed, the sweeps left nothing
  tagged in the test account, the count tripwire found the bystander mailbox unchanged, and none of
  the 11 failures was Office's. The machine rests on a new checkpoint holding the re-armed grace. On
  2026-12-15, 2.56 days before that grace ran out, it was re-armed a second time (220 (a)): 30 days
  again, to about 2027-01-14, and one re-arm left, in a checkpoint of its own that the runner now rests
  on, `CP-11-OFFICE-REARMED-2`; an older checkpoint brings back a grace that has run out. The last
  re-arm is due about 2027-01-14, and once the grace it gives runs out, about 2027-02-13, only a volume
  key the maintainer supplies keeps the machine making items (220 (c)).

- ✅ **The live test that renames and moves a folder no longer fails when Outlook lists it late.**
  The live test that times how fast the index follows a folder rename and move reads the folder's
  ID under its new parent right after moving it. On the copy of the indexed test machine the parent
  read before the move did not list the folder yet, and the test failed on that read alone. The
  test helper now opens the new parent again and looks once more, for at most five seconds.

- ✅ **The audit log's eight-writer test passes on a busy machine, and still checks the lock's promise.**
  With the writer lock on, it demanded that no line was ever written without the lock and that the
  whole file was in time order. On 2026-11-17, with three build runs and four Outlook test machines
  on one host, writers waited longer than the lock's 2 s and appended without it, as the product
  does by design, marking the line `lock="timeout"`: 12 of 1,000 lines on one build machine and 1 on
  another, and the test failed on both. It now checks what the product promises instead: every line
  written without the lock says so, exactly as many per writer as that writer's own count of
  appends that ran out the wait, the lines written under the lock are in time order, and most lines
  were written under it. How many lines waited it out goes to the test's output. A new test holds
  the lock until three writers have each run out the wait, so that path is checked on every build,
  not only on a busy machine. The lock's wait is unchanged.

- ✅ **The signature test swaps one signature for another and checks the first is gone.**
  The test meant to prove that a draft's signature can be replaced applied the same signature a
  second time, through a test-only path that saves in a way measured to keep nothing, so it passed
  whether or not anything changed. It now replaces the signature with a different one through
  update_draft, checks that the first is gone and the second is there once, then removes it with
  "none". The test-only path is deleted.

- ✅ **The test machines' account password never expires, so runs on the build machine log on again.**
  Windows expires a password after 42 days, and nothing in the testbed said otherwise. The build
  machine was installed on 2026-10-03, so its base checkpoint would have refused every run's
  PowerShell Direct logon from 2026-11-14, the day the Exchange machine's did ("The credential is
  invalid"). The Outlook test machines' passwords would have expired on 2026-10-27, after their
  frozen clocks' instants, so only a run from an unfrozen checkpoint met it. The flag was set in
  every checkpoint a runner restored then: the build machine's `CP-03-SDK-TEST-READY-UTC`, made
  again under its own name from the old one with its clock held back so the password still worked,
  and the Outlook machines' new frozen checkpoints `CP-22C-FROZEN-CLOCK` and `CP-16B-FROZEN-CLOCK`,
  whose frozen instants moved 27 and 28 seconds. The .NET 11 checkpoints the runners restore now
  were made from those and hold it too. A new test machine sets it at its first logon, and the
  answer-file builder refuses to build one whose first-logon script would not. On the Exchange test
  machine, which no runner restores from a checkpoint, it was set from its console on 2026-11-17,
  the password itself unchanged, and checkpoint `CP-07-TEST-ACCOUNT-READY` holds it.

- ✅ **A test-machine restart refuses Outlook's own Office dialogs instead of waiting behind them.**
  The restart script refused only classic Windows dialogs, so Outlook's start-up "Check out our new
  look" theme dialog went unseen on the Exchange test machine on 2026-10-08: Outlook ignored the
  request to quit for half an hour, and had never added the new mailbox to Windows Search either. The
  script now names and refuses that kind of dialog too.

- ✅ **The live tests find a mail store in the search index the way the server itself does.**
  They now find it also when no sample of indexed mail reaches it and no address names it. On the
  test machine with the 160,000-item measurement store, thirteen tests stopped before measuring
  anything because of this. Nothing that ships to users is affected.

- ✅ **The sweep-cost measurement script no longer creates missing folders or times the wrong one.**
  It used to ask Outlook for a data file's standard folders in a way that creates the missing ones.
  The measurement mailbox on the indexed test machine has no Inbox, Sent Items or Junk Email of its
  own - its mail sits in stand-in folders - and the way the script asked Outlook for them is the way
  that, on the test machines' other data files, created a missing Junk Email folder and answered an
  Inbox request with the file's hidden root. The script now finds folders the way OutlookAI's own
  sweep does, says which ones that sweep skips, and times the stand-ins separately, labelled as
  folders the sweep never reads (D101). The script had never run: its first run, against that
  mailbox, also found that it could not walk a single folder - PowerShell turned every Outlook
  collection it handed on into a plain list - which is fixed too. OutlookAI's own sweep was measured
  against the same mailbox and was right: it reads the one standard folder the file has, Deleted
  Items, and does not count the three it lacks as gaps.

- ✅ **Rebuilding a test mailbox waits for a file that another program still holds.**
  It waits for up to a minute after the rebuild's first step, and no longer stops with the test
  mailbox emptied and the test run lost. It happened twice in a day. Nothing that ships to users is
  affected.

- ✅ **The health check's test expects a problem, not advice, when the search index holds no mail.**
  The first full run on a test machine caught the test asking the wrong question there. The tool
  reports an index that can be reached and holds no mail as a problem, and the test now looks for
  that.

- ✅ **Mailbox checks work on a test machine that runs none of the search-index checks.**
  The check that the local mail server answers, the check that no mail is left queued from an
  earlier run, and the nudge that asks Outlook to fetch mail while a check waits for it now switch
  on for every run, not only when an index check happens to be selected - and every check that sends
  itself mail now waits through that nudging helper. On the first full run on a test machine, three
  checks timed out with their mail sitting on the local mail server, because Outlook's one fetch had
  finished a moment before the mail arrived and nothing asked again. Nothing that ships to users is
  affected.

- ✅ **A mailbox check that finds nothing to check says so, and the run's summary lists it.**
  Many of these checks walk a list the machine supplies: the shared mailboxes it opens, the mail
  accounts its signature settings name, the mail it holds with an attachment, the helper processes
  still running. An empty list meant that nothing was looked at, and the check passed as if it had
  been. Every run now prints how much each of them covered, and one with nothing to look at prints a
  line that starts with PROVED NOTHING and names what was missing and how to supply it. The test
  machines' runner counts those lines and lists them in the run's summary. On a machine declared the
  reference machine the same gap fails the check, but no live test has run there since 2026-10-03
  (Q116 (a)). Three checks also changed in themselves. The check that a search always answers passed
  on any error at all, the very failure it exists to catch; now a search has to answer, or refuse
  and give its reason, and any other error fails the check. The check that Outlook recovers after it
  exits stood aside, green, when mail was waiting in the Outbox or a person might be using the
  computer. A full Outbox now fails it on every machine: it cannot run without closing Outlook,
  which is never done while mail is queued, and on a test machine nothing but a test queues mail. A
  sign of a person fails it on a test machine, where nobody is at the keyboard. It also looks for
  unsent mail and open compose windows when no Outlook window was open, which it used to skip. The
  check that a shared mailbox's messages open from a folder the search index lists flat waits up to
  five minutes for Exchange to finish listing that folder before it gives up. The maintainer decided
  them one by one (Q57, Q76, Q101). Checks that need no mailbox pin each of these, with a control
  that fails against the old code. Nothing that ships to users is affected.

- ✅ **The project's own tests no longer write into your real OutlookAI audit log.**
  The audit log (`%LOCALAPPDATA%\OutlookAI\audit.log`) is OutlookAI's record of every draft, saved
  attachment, move, archive, send and signature change it makes, and a draft or send whose line
  cannot be written is reported as an error - but the project's automated checks drive those same
  paths with stand-in mail, and every one of them added a line to the real log of the computer that
  ran them: when it was last counted, almost two lines in three were test noise. Every test run now
  writes its audit lines to a throwaway folder of its own under the temporary folder, deleted when
  the run ends, and a test run can no longer write the real log at all - anywhere outside the
  temporary folder is refused before anything is created. One check went further and made the mail
  server itself write a line to the real log on every run; it now runs inside the test process, and
  the checks that talk to the mail server refuse to ask it for that kind of call. All of this is
  proven without opening the real log, which your own OutlookAI may be writing to while the tests
  run, and the proof was shown to fail on the old code. Lines already in the log are left as they
  are.

- ✅ **The test machines' session runner no longer reports success for work that exited with a failure.**
  Work handed to it as a piece of script text used to be pasted into the runner's own script, so a
  deliberate exit with an error code ended the runner itself and the result it recorded was success;
  and text with a syntax error left no result at all, so whoever started it waited out the whole
  time limit. That work now runs as a script of its own, the way work handed over as a file always
  has, so its exit code, its errors and its syntax errors all come back as they are, and work handed
  over as a file behaves exactly as before. Shown on the maintainer's machine under both versions of
  PowerShell, with the old runner alongside as the control; the same check on a test machine is
  recorded as still to do.

- 📦 **A build of the add-in outside Visual Studio no longer switches the builder's own Outlook to it.**
  Every build used to register itself with the Outlook on the machine that built it and mark itself
  as trusted, so a developer's Outlook ended up loading whichever build folder had been built last -
  and cleaning a build removed the add-in from Outlook altogether, installed copy included. Building
  inside Visual Studio still registers, because debugging needs it. A new developer script puts a
  build on your own Outlook only when you ask for one - copied out of the build folder first, so
  later builds cannot change it underneath you - takes it off again by putting the installed release
  back, and reports which build Outlook will load at its next start.

- ✅ **Four faults the first real build of the test machines' small mailboxes found are fixed.**
  The mailbox owner was never a proper recipient of the mail addressed to them, because Outlook
  refused the form their address was written in; mail meant for a data file's Inbox was filed in a
  hidden folder nobody could see, because such a data file has no Inbox and Outlook handed back its
  hidden top instead; trial items the builder writes and deletes before a build were left in a
  different mailbox nobody had allowed, because Outlook files a new unsent mail in the default
  mailbox's Drafts; and asking Outlook for standard folders created ones the mailbox was meant not
  to have. The builder now writes the owner in a form Outlook accepts and checks exactly that before
  building, files mail only into folders Outlook shows (a visible stand-in folder where a data file
  has none), writes mail into a mailbox that is not the default one only in the one way a test
  machine showed stays in it, checks where every first save landed and removes it there, clears its
  own trial items from every other mailbox before and after, and never makes Outlook create a
  folder. The unindexed test machine's trial runs confirmed each fix, and on 2026-10-03 all three
  mailboxes were built on both machines and read back whole.

- ✅ **The test machines' second mail account has a real Inbox, no longer a hidden folder.**
  Its data file used to be created empty and attached, and such a file has no Inbox, so the
  account's mail would have gone where Outlook shows nothing. Outlook now makes that data file
  itself, as the default data file of a throwaway profile - which gives it every standard folder -
  and the setup checks it has a real Inbox and holds nothing before it is named, attached, and made
  the account's delivery folder. The setup script also refuses a data file with no real Inbox,
  checks the delivery folder when it verifies the account, and no longer creates a Drafts folder
  while it is only meant to be reading. Built this way on both test machines, where the account now
  delivers into its own Inbox: on the unindexed one first, then on the indexed one, rebuilt from a
  checkpoint taken before its old account and taken through the rest of its setup again - the search
  index, the local mail server, the add-in, the signature and the test suite - each proven again,
  with its mail searchable throughout. The search index there now files that account's mail file
  under the account's address, instead of under the generic name another mail file on the machine
  also had. The rebuild also showed that the test machines' automatic approval of Outlook's security
  prompt must be in place before this setup runs, not after: without it, one of the setup's reads
  stopped on the prompt about two minutes after a restart, although Windows reported the antivirus
  as up to date, so the build instructions now put that step first.

- ✅ **The mailbox tests no longer add folders to the test machines' mailboxes.**
  The check that every test run leaves each mailbox as it found it, and the clean-up that removes
  the tests' own messages, asked Outlook for each mailbox's standard folders in the same way the
  product used to - the way that makes Outlook create any that are missing. On a test machine that
  added a "Junk Email" folder to mailboxes the tests are never allowed to change, before the check
  had even recorded what it would compare against. Both now look folders up without ever creating
  one, exactly as the product itself does since this release's fix for POP3, IMAP and data-file
  mailboxes; a folder they cannot confirm exists makes the leftover-message count fail loudly rather
  than count it as empty; the read-only archive test now also proves that no mailbox's folder list
  changed; and the two archiving tests expect the Archive folder to be created, and reported,
  exactly when a test machine's mailbox had none. Nothing that ships to users is affected.

- ✅ **The project's own tooling runs on the PowerShell that ships with Windows.**
  The test machines therefore never need anything extra installed. Ten scripts declared they worked
  on it and did not: they worked out where the project lives in a way that version leaves blank at
  that moment, so they failed before doing anything - including three of the checks the project's
  build runs on every change. They now run under both that version and the newer one, verified by
  running each under both. A second, quieter failure is fixed as well: when a script ran another
  program and captured that program's error output, the older version stopped the whole script at
  the first line the program wrote there - even a progress report - before the script could see
  whether the program had succeeded. The tool that makes a test machine's install disk did exactly
  that on its own "0% complete", and the measurement-mailbox builder would have lost its tool's real
  exit code and message the first time the tool printed a warning. Six scripts now read that output
  safely under both versions and still stop on a real failure exactly as before; the privacy check
  and the pre-release measurement gate no longer need the newer PowerShell installed to run their
  own sub-checks; and one character the older version would have misread was replaced. A new check,
  `Tools/Checks/check-powershell-51.ps1`, fails on all three kinds of mistake in any script, and a
  release runs it and the project's other checks under the version that ships with Windows as well
  as the newer one, so none of this can quietly come back. Nothing that ships to users is affected.

- ✅ **The indexed test machine's mail is in Windows Search at last, and the other is really kept out.**
  The machine had never held a single one of its 20,000 test mails in its search index, and the
  reason turned out to be the way every tool on the test machines starts Outlook: with administrator
  rights. Outlook started like that quietly switches its Windows Search integration off - no error,
  no prompt, no log entry, and Outlook's own "is search working" flag simply reads false - while the
  same Outlook started the ordinary way registers itself with Windows Search within seconds and had
  the whole test mailbox indexed in under ten minutes; that was shown on one machine, from one saved
  starting point, changing nothing but how Outlook was launched. The fix has two parts. Whether a
  test machine's mail belongs in the index is now set through the documented Windows interface the
  Indexing Options window itself uses - reached through hand-written declarations of that interface,
  checked against Microsoft's own definition line by line and held in place by two independent
  checks, each shown to fail when a single declaration is moved or altered. And the mail is then
  indexed by starting Outlook the ordinary way, which a new script does, because the setting on its
  own indexes nothing: Windows Search only takes in what a running, non-elevated Outlook hands it.
  The check that reports a machine's index state now asks Windows Search itself whether the mail is
  in or out and why, counts the indexed mail per mailbox, only calls a machine indexed once indexing
  has actually finished rather than merely started, and no longer reports a working index as missing
  when it runs in the first seconds after a restart. Taking mail out of the index now actually does
  so, in an order that was measured rather than assumed: the Windows policy setting the old script
  relied on turned out not to remove anything - Windows Search still counts the mail as included -
  so the script now writes the same kind of exclusion rule the Indexing Options window writes, waits
  while Windows Search deletes the mail it had already indexed (about four and a half minutes for
  20,000 mails), and only then applies the policy and restarts the search service, because
  restarting it during that wait was found to make Windows Search drop the deletion - the mail was
  all still there after a reboot. An Outlook started on top of the exclusion left it in place, and
  on a machine that was never indexed the policy on its own did keep Outlook from adding itself.
  Test machines are also now restarted gracefully: the restarts on record used a Windows command
  that, as Microsoft documents, force-closes every open program whenever it is given a delay - and
  most were given one - so any Outlook still running was shut down with its mail files open. A new
  script closes Outlook the way the project's mailbox-safety rules require - refusing while a draft,
  a dialog or an unsent message is open, and never killing it - and only then restarts the machine
  without force. Nothing that ships to users is affected.

- ✅ **A timed-out mailbox operation in the measurement tools stops, no longer left running.**
  The tools that build the project's measurement mailbox drive Outlook on a dedicated worker, under
  a time limit. When that limit ran out the tool reported failure and returned - but the worker
  carried on, still holding Outlook and still working, until the whole program exited. For a read
  that wasted effort; for anything that WRITES it meant an abandoned session still changing the
  mailbox after the caller had been told it had stopped, and the obvious next move - run it again -
  would then have put two writers on the same mailbox. The worker is now asked to stop at a safe
  point, the tool waits for it, and it reports which of two things happened: it stopped cleanly, and
  how far it got; or it did not answer, in which case it says so loudly and says not to re-run.
  Those are different situations inviting opposite responses, and they now also produce different
  exit codes, so a script can tell them apart. The check that makes this work is built into the
  loops themselves rather than added alongside them, so the mistake cannot quietly return.
  Separately, the time limit was being spent on starting Outlook before any work began - which is
  what actually ran out on the test machine twice - so starting up now has its own allowance, and
  the limit on the work itself only counts time in which nothing progressed. Nothing that ships to
  users is affected.

- ✅ **The measurement-mailbox builder checks what it built, and no longer fails a correct build.**
  The builder fills a test machine's data file with made-up mail, records every item in a manifest
  file as it goes, and then reads that manifest back to check what it actually produced - the check
  that exists because an early run once created every single item in the wrong folder and reported
  success. That check had never once run: the builder was still holding the manifest open for
  writing when it tried to read it, Windows refuses that combination outright, and a complete,
  correct build ended in a file-in-use error. The reader now tolerates a file someone else is
  writing, the builder closes the manifest before checking itself, and three tests pin it, including
  one that deliberately reproduces the refusal. Once the check ran, it failed every correct build
  over the builder's own trial mail. Before writing anything the builder runs two short trials
  against the target data file - one to find out where that file will really file mail, one to find
  out whether it will accept back-dated mail - and each trial creates a throwaway mail and deletes
  it again. But deleting mail in Outlook moves it to Deleted Items, so every one of those items
  stayed in the data file permanently, under an identity nothing had written down: six to eight for
  one build, and twelve to sixteen for a build done the documented way, which runs the trials twice.
  The check counted them as mail of the mailbox and announced that it held an item more than once
  and that twelve were in the wrong folder, which means that every measurement taken against it is
  worthless, about a mailbox that was in fact perfect. The trials now clear up after themselves,
  both after each item and once before they start, so a data file carrying residue from an older
  version is cleaned by the next run that touches it. The identity of each throwaway item is
  recorded the instant the item exists rather than three steps later, closing the window in which an
  interruption left one that nothing could ever remove. And the check counts them separately and
  names them for what they are, which gives the duplicate warning back the only meaning it was ever
  written for: a build interrupted so late that it created the same mail twice. The rule deciding
  which mail the clean-up may touch is pinned by ten tests that need no mailbox at all - it deletes
  mail, so what chooses its targets has to be checkable on a machine that has none. Nothing that
  ships to users is affected.

- ✅ **The leftover-mail check covers every watched mailbox and never deletes where no test may write.**
  After every run against real mailboxes the suite proves that no test-created mail remains
  anywhere. The clean-up behind that proof had two faults. It deleted whatever carried the suite's
  own tag in every mailbox on its list, and that list includes the 20,000-item measurement mailbox
  and the untouched account the suite watches as its evidence that nothing strayed. Those carry a
  different tag, so nothing matched, but what kept them safe was the data rather than the code. And
  the list left out every shared mailbox the profile opens, so a stray test mail landing in somebody
  else's mailbox was invisible: the separate guard that watches for lost mail only fires when items
  disappear, and this would be one appearing. The check now visits exactly the mailboxes that guard
  watches. In any mailbox no test may write to it counts and never deletes, every run states in
  writing which mailboxes it left alone, and a tagged item found in one fails the run, naming the
  mailbox and how many there are. Nothing that ships to users is affected.

- ✅ **One mailbox test no longer blames Windows Search for its own query running out of time.**
  The test creates a mail with three kinds of attachment and then waits up to 90 seconds for Windows
  to index it, asking every 5 seconds - but each question was allowed to take 60 of those 90
  seconds, so a single slow one consumed most of the wait and the test then reported that the
  indexer had not got round to the mail. Each question is now bounded at 15 seconds; one that runs
  out costs a single missed attempt rather than failing the run, and the run reports how many
  attempts it actually got. A real failure of the search provider still fails the test, told apart
  from a question that simply ran long. And if every attempt is lost the test says in plain words
  that it proved nothing, instead of stating something about the indexer it never measured, and says
  what a slow indexer looks like instead: its questions complete and keep coming back empty. On a
  machine declared the reference machine that case fails the test (Q57), but no live test has run
  there since 2026-10-03 (Q116 (a)). Nothing that ships to users is affected.

- ✅ **Three mailbox tests that could not have run at all declare what they need, and can run.**
  A safety check added earlier makes the test client refuse to call the tools that always reach
  Outlook unless the test has declared that it means to - and three tests that do mean to never made
  the declaration, so they would have failed on their first call. They are in the tier that no
  automated run executes, which is why nobody found out. Fixed, and the check that catches the
  opposite mistake now catches this one too.

- 📝 **The rebuild notes say where the Office installation media really lives.**
  The rebuild notes pointed at the maintainer's Downloads folder, which was purged without warning
  once already; the media is in the repository's own scratch directory. The notes now say so, and
  say plainly that it is a precondition someone has to put back if that directory is ever cleaned.

- 📝 **The notes say what an expired Office licence does: Outlook still reads, but makes no new items.**
  They claimed that Office drops into "reduced functionality", a term that does not exist for this
  edition of Office, borrowed from a much older product and from a different kind of licence, and
  one whose view-and-print restriction has never applied to Outlook. Measured on a test machine on
  2026-09-15, a week after its 30 days of grace: Outlook ran, every read this project uses worked,
  and an Outlook started by a program was up in 3.7 s with no prompt. The false version had made a
  monthly rebuild of these machines look like a hard deadline, and that rebuild was dropped the same
  day. Writing was not measured then. The Exchange test machine showed the rest in November: past
  the grace Outlook there makes no draft, mail or other item through its object model, and a start
  with a window waits behind Office's activation wizard, until the grace is reset. The two other
  Outlook test machines have their clocks frozen inside the grace. The exact way to read the licence
  state is recorded too, including the three easy ways to get it wrong.

- ✅ **Each test machine's measurements and logs go to a folder of its own, no longer overwritten.**
  Comparing the two machines is the entire reason there are two, and the results of both were
  collected into one shared folder under fixed names, so every second collection overwrote the first
  and the loss looked like nothing at all. One file deliberately stays in the shared folder: the
  record of the made-up mail built into a machine. It is the only thing that can remove that mail
  from a real mailbox afterwards, and it also says whether the mail is still recent enough to
  measure against. It is named after the set of mail rather than the machine; the two machines' sets
  now have distinct names chosen to say which is which, and keeping the records together is what
  makes two sets wrongly given the same name collide where a person can see it. Collecting refuses
  to replace any file whose contents differ unless explicitly told to, and says which kind of loss
  it is preventing. Files left in the old shared folder by an earlier collection are named on every
  run and never moved, because which machine produced them was never recorded and a guess would be
  worse than a gap.

### Security

- 🔒 **A mail cannot have the AI pane send a file of your PC to Claude.**
  Claude Code replaces `@` with a path behind it, as in `@C:/Users/<user>/Documents/notes.txt`, by
  what that file holds, a folder by the names in it, and it does so in a run without tools too. A
  pane request holds the quoted mail, so a mail with such a path in it had that file sent along to
  Anthropic, and could ask for its text in your reply. v3.1.0.325 has this fault. Every request now
  starts Claude Code with `CLAUDE_CODE_DISABLE_ATTACHMENTS`, its own documented switch, and with every
  read of a file denied, so that one still holds where the other is ever dropped or turned off. A path
  in a mail stays the words it is. Your own `CLAUDE.md` and the files it imports still count. Measured
  against a stand-in for Anthropic's service, with a file, a folder and a picture, each lock by itself
  and both together: on Claude Code 2.0.76 to 2.1.358 nothing of them was sent, also when your own
  settings or environment turn the switch off. A Claude Code too old for the pane is refused, as
  before. An organization's policy that turns the switch off was not tried. Nothing else in a mail made
  Claude Code read or fetch anything: a path to another computer, of which this PC made no connection,
  a web address, or a line that starts with `/`, `!` or `#`.

- 🔒 **AI pane requests run without tools, servers or a transcript, in an empty folder.**
  A request holds the text of mail that others wrote, and Claude Code ran it with the tools, the
  registered servers and the folder settings it would have for you. It now gets no tool and no
  server, whatever your own Claude Code settings allow, saves no transcript, and runs in a folder of
  OutlookAI's own that holds nothing. A Claude Code too old to be started that way is refused, with
  the command that updates it. Your own instructions and hooks for Claude Code still apply. The
  model set in Claude Code itself counts only when OutlookAI Settings says "Let Claude Code decide",
  and its effort setting does not count.

- 🔒 **The draft tools refuse an attachment path that crashes Outlook or that Outlook will not attach.**
  They used to hand Outlook any absolute path to a readable file, and a `\\?\` path crashes
  OUTLOOK.EXE inside `Attachments.Add`. On a test machine it did so four times out of four, whatever
  the file was called, so one call to `new_draft`, `reply_draft`, `replyall_draft`, `forward_draft` or
  `update_draft` could crash your Outlook. Outlook also refused a file named after a Windows device
  (`CON.txt`), an alternate data stream (`file.txt:stream`) and a path of 304 characters, and the
  draft was made without the file. These are now refused before Outlook is asked anything, and the
  rest of the call with them: a `\\?\` path, with the ordinary path to give instead; a file named
  after a device; a `:` that is not a drive letter's; and a path longer than 259 characters.
  `\\.\C:\...` and `\??\C:\...` attached the right file and are still accepted, and any other device
  path, such as a pipe, is refused. Each refusal says what to do instead, and so does the
  `attachments` description of each draft tool. The rules about Windows names are shared with
  `save_attachment` and `manage_signature` (`WindowsFileNames`). On the test machine the refused calls
  made no draft and left Outlook running, and ordinary files still attached, a path of exactly 259
  characters among them (Docs/live-tier-on-the-vm.md section 4.11).

- 🔒 **`save_attachment` saves only into OutlookAI's own download folder and folders inside it.**
  It used to save into any folder the assistant named. The sender of a mail chooses an attachment's
  content and its name, and the assistant that reads the mail chooses the folder, so a mail could
  talk it into saving its attachment in the Startup folder, where Windows opens it at the next
  sign-in. Now it saves in `%LOCALAPPDATA%\OutlookAI\scratch\attachments`, or in a folder inside it
  named by a relative path such as `invoices`, and refuses anything else with nothing written. The
  refusal tells the assistant to copy the file elsewhere with its own file tools, under their own
  permission rules (decision 198 (a)), and the tool's description says the same. A folder is judged
  by where Windows really puts it. `..` is resolved; network and device paths (`\\server\share`,
  `\\?\`, `\\.\`), a `:` that is not a drive letter's, and folder names Windows would change are
  refused on their text; junctions, symbolic links and 8.3 short names are followed to the folder's
  final path before it is compared. The server checks the folder before Outlook is asked anything,
  its Outlook process checks it again before it opens the mail, and the writer checks it before and
  after it makes the folder. OutlookAI's own download folder may stand on a network share, as it does
  where a company keeps its people's Windows folders on a server. The sender's file name is made safe: separators, `:` and the other
  characters Windows cannot store become `_`, a device name such as `CON` gets a leading `_`,
  trailing dots and spaces go, and so do the Unicode controls that can make `exe.pdf` read as
  `fdp.exe`. A file is never replaced. The name is claimed by creating an empty file that must not
  exist yet, without following a link of that name, and a taken name gets ` (2)`, ` (3)` and so on.
  All of the tool's file writing is in one class, `AttachmentFileWriter`. A test machine showed it
  end to end, through the shipped server too: Outlook wrote each attachment into the file claimed
  for it, a name holding a direction control was saved under its safe name, a name too long for the
  folder was shortened with its extension kept, and a junction in the download folder that led out
  was refused by the server and again by its Outlook process. `manage_signature` now also refuses a
  device name before a dot, such as `nul.backup`, which Windows reads as a device too.

- 🔒 **The installer removes the trust Office saved for add-ins signed with the leaked old key.**
  Clicking Install on Office's "Publisher cannot be verified" prompt for OutlookAI v1.0.0.1 to
  v2.3.1.111 saved a trust entry under `HKCU\Software\Microsoft\VSTO\Security\Inclusion`: where
  the add-in was, and the public key that signed it. From then on Office loads any add-in at that
  place signed with that key without asking. It never looks at the certificate, and that key's
  private half is public, so anybody can sign with it. Every install, update and uninstall now
  removes each entry that holds the leaked key, found by the key alone and wherever it points.
  Entries for other keys stay, among them the one for the current release. Microsoft documents the
  entry as a location and a public key, and the runtime's own code compares those two and nothing
  else. On a test machine the installer and its uninstaller each removed three planted entries for
  the leaked key, spelled three ways, and kept every other entry (Docs/live-tier-on-the-vm.md
  section 4.8).

- 🔒 **The installer removes the leaked old signing certificate from every certificate store it can change.**
  That certificate signed OutlookAI v1.0.0.1 to v2.3.1.111, and its private key became public, so no
  computer should trust it. Installing or updating already removed it from your Trusted Publishers
  store. Every install, update and uninstall now also removes it from your Intermediate
  Certification Authorities and Trusted People stores, and from the computer's stores too when the
  installer runs with administrator rights. It is found by its thumbprint,
  E205060633DD7062D4F90033130542948A69D068, and nothing else. Your Trusted Root Certification
  Authorities store works differently: Windows asks you to confirm every removal from it, in a
  window titled Root Certificate Store whose default answer is No, and the removal waits for your
  answer; on a test machine it was still waiting after two minutes. So when the certificate is in
  that store, an install or uninstall you run yourself first says why and then
  waits for your answer, and an automatic update leaves it for the next install you run. A test
  machine showed all of this (Docs/live-tier-on-the-vm.md section 4.8). The installer carries no
  copy of the certificate and never adds it to the Disallowed store (decision 193 (b)).

- 🔒 **The project's public history no longer holds personal data.**
  Names of people, a shared mailbox and its domain, and the maintainer's own mailbox and machine names
  had got into old versions of files and into commit messages. On 2026-12-31 every commit since the
  first that held any was written again with placeholders in their stead: 2,989 of the 3,148 commits,
  and with them the tags v3.0.0.319, v3.0.1.321 and v3.1.0.325. No commit was lost, the newest version
  of every file stayed as it was, and a scan of all 19,100 objects found none of the values. The
  releases and their installers are the ones they were, so an installed OutlookAI goes on updating.
  A clone made before that evening has to be made again. The commit IDs that files here quote now name
  the new commits, 464 of them in 44 files. GitHub still serves a replaced commit to whoever knows its
  ID, until its Support clears them on request, and copies that others made are out of reach
  (decisions 183 to 193 and 283).

- 🔒 **The add-in and the MCP server load Windows DLLs only from System32.**
  Each of their P/Invoke declarations names a Windows DLL by file name alone, and Windows looked for
  such a DLL in the program's own folder first: for an installed copy, the per-user install folder
  under `%LOCALAPPDATA%`, which any of the user's own processes can write. Every assembly of the
  add-in and the server now carries `DefaultDllImportSearchPaths(System32)`. The .NET SDK's security
  analysers found it (CA5392) the day they were turned on.

## v3.1.0.325 - 2026-08-15

- Make registering the mail server with Claude Code your choice instead of something that just happens: OutlookAI no longer adds itself to your personal Claude Code configuration on its own. A "Make available in all my Claude Code projects" tick box in OutlookAI Settings turns it on, and unticking it removes the entry again - which is also the tidy way to take it out before uninstalling. If OutlookAI was already registered before this update it stays registered and the box starts ticked, so nothing you already had working changes.
- Add the mail server to a single project instead of all of them: a new button in OutlookAI Settings lets you pick a folder and writes a `.mcp.json` there, so the server is available in that project alone. The entry is written with a portable path rather than one pointing inside your own user folder, so the file is safe to commit - a colleague who has OutlookAI installed gets a working server, and one who does not simply sees it fail to connect rather than anything breaking. Claude Code asks you to approve the server the first time you open that folder; that is its own security prompt and is meant to happen. There is also a Copy CLI command button if you would rather add it by hand.
- Fix a mail-server registration you wrote yourself being overwritten every time Outlook started: an entry that left out the optional type field was treated as damaged and rewritten on each start. Such an entry is now recognised as valid and left alone.
- Fix folder-scoped searches being able to run on far longer than intended: sweeping a folder and its subfolders counted only the folders it successfully read against its own limit, so calendar, contacts and unreadable folders were walked for free and a deep or wide mailbox could keep a search going with no bound at all. The sweep now counts every folder it visits, stops at a sensible depth and time limit, and says in its result when it stopped early rather than quietly returning less.
- Fix the setup instructions for the Claude Code CLI sending you to the wrong installer: OutlookAI looks for the CLI where the official installer puts it, but the instructions told you to install it with npm, which puts it somewhere else entirely - so the writing sidebar reported Claude Code as not installed even though `claude` worked perfectly in your terminal. The instructions now point at the official installer, the Node.js requirement is gone (it was only ever needed for the npm route), and when the CLI still cannot be found the message names the exact location OutlookAI looked in and says plainly that your PATH is not searched.
- Ship the Office runtime inside the installer instead of downloading it: the Visual Studio Tools for Office runtime OutlookAI needs on a machine without Office is now carried in the installer itself, so setup no longer depends on a Microsoft download address staying valid - which is exactly what broke. The installer is larger as a result, and still comfortably small enough for automatic updates to keep working.
- Explain the security prompt you see the first time Outlook starts after installing: Windows asks you to confirm OutlookAI's customization and shows the publisher as unverified, because OutlookAI is signed with our own certificate rather than a commercial one. Clicking Install is expected and happens only once on a machine. The README now describes the prompt, gives the certificate fingerprint so you can check it yourself before accepting, and explains how to recover if you clicked "Don't Install" and the add-in never appeared.
- Fix setup silently failing to install the Office runtime it depends on: the Microsoft address setup downloaded the Visual Studio Tools for Office runtime from stopped being a file and became a web page, so setup saved that page as if it were the installer and ran it, and the runtime was never installed. Setup now downloads it from a direct address, and every prerequisite it fetches is checked to be a real Windows program before being run - so if an address breaks like this again you are told, instead of setup appearing to succeed. This only ever affected machines with no Office installed, because Office brings that runtime with it.
- Remove the .NET Framework 4.8 download from setup: every Windows version OutlookAI supports has included it since Windows 10 1903, so that download could never actually run. If it is somehow missing, setup now tells you and points you at Windows Update instead of quietly trying to fetch it.
- Clean up after yourself when uninstalling: uninstalling now removes OutlookAI's own registry settings - your Outlook tuning preferences and the mail server's registration state - instead of leaving them behind for good. Your Outlook configuration itself is still left exactly as it is, as it always has been. One consequence worth knowing: because the tuning preferences go too, uninstalling and reinstalling starts you from the defaults again.

## v3.0.1.321 - 2026-08-08

- Fix the add-in not loading at all after installing: since v2.3.3.141 the installer put the add-in's files in a folder layout Outlook could not load them from, so an installed OutlookAI silently disabled itself on the first Outlook start and left you with no ribbon button and no writing sidebar. The installer now places them where Outlook looks, and an install is checked at build time so this cannot ship again. If you are on v2.3.3.141, v2.3.4.145 or v3.0.0.319 you must install this update by hand - a disabled add-in can never update itself.

## v3.0.0.319 - 2026-08-08

- Add the OutlookAI MCP server: a local server that lets AI agents such as Claude Code work with your mail - it searches all locally indexed Outlook mail (all accounts, delegate mailboxes and attachment contents) in milliseconds.
- Install the mail server with the add-in: it now ships in the same installer, under a McpServer folder next to the add-in, and both carry the same version so one update covers both. The server needs the .NET 10 runtime (the base runtime, not the desktop one), which the installer downloads and installs for you like it already does for .NET Framework 4.8 and the VSTO runtime. As with those, an automatic background update does not install prerequisites - it runs unattended after Outlook closes and cannot ask you for permission - so if the runtime is missing OutlookAI Settings says so and links to the download; the add-in itself is unaffected either way.
- Register the mail server automatically, and keep it registered: on every Outlook start OutlookAI points Claude Code at the installed server and repairs the entry if it has drifted, so there is no setup command to run any more. Your Claude Code configuration is treated as the file it is - a configuration that cannot be read is never rewritten, everything unrelated to OutlookAI is left byte for byte as it was, the previous file is kept as a backup, and an entry that is already correct is not touched at all. If Claude Code is not installed, or the .NET 10 runtime is missing, nothing is changed and the reason is shown in OutlookAI Settings. The health report also states whether the registration matches the server that is actually running.
- Replace running mail-server processes cleanly on update: an agent session starts its own copy of the server, so several are usually running when an update arrives. Setup now stops the ones it is about to replace before replacing them; a session simply starts a fresh copy on its next mail request.
- Make every search always fresh: results automatically include mail that arrived seconds ago, sweeping the Inbox, Sent Items, Deleted Items and Junk Email - or, when you search one folder, that folder and its subfolders - so mail a mail-server rule files straight into another folder is found immediately instead of only once the search index catches up. The sweep is cached for about 10 seconds so rapid repeated searches stay instant, falls back to index results with a clear freshness warning when it cannot run (for example during an add-in update) instead of failing, and every result reports which folders it covered.
- Match search words across the subject and the body: a word is found in either, and in a multi-word search each word may match in a different one, so subject-phrased terms (alert prefixes, ticket tags, invoice numbers) and mail with one word in the subject line and another in the message text are no longer missed. A search_in option narrows a search to just the subject or just the body when a word is noisy in the other.
- Search inside every kind of attachment, not just documents: images, forwarded .msg/.eml messages, calendar invites, audio and video are now searched too, so a mail can be found by what is written inside anything attached to it, in shared mailboxes as much as in your own - and searching got slightly faster rather than slower.
- Add an include_subfolders option to mail search, on by default: a folder search covers that folder and everything under it, and switching it off searches that one folder only - identically in all three search paths, so the exhaustive scan of a folder is never quietly narrower than a normal search of it.
- Add exhaustive search mode, a true/false option on the same search tool: a folder- or date-bounded scan straight through Outlook that bypasses the search index, for when the index is stale or correctness matters more than speed. Searches advise when the index is stale enough to warrant it, and the scan honours its 2-minute limit per folder and reports how far it got instead of running on and still claiming success.
- Fix mail in a shared (delegate) mailbox's subfolders being effectively out of reach: searching a path like "Inbox/2025 invoices" there returned nothing at all, with no error, as if the folder were simply empty, and mail found in such a folder could not be read, opened in Outlook, followed as a thread or have its attachments saved. Both now work, and two consequences of how shared mailboxes are indexed are reported rather than hidden: a search that cannot be narrowed to the subfolders you asked for covers the whole shared mailbox and says so, and if that mailbox has two folders with the same name the results may include both.
- Fix a search for words inside attachments also returning ordinary mail that merely matched on subject or body: such a search is now purely attachment matches, and the assistant is told that the freshest mail is not covered by it until that mail has been indexed.
- Fix mail search failing outright on a folder whose name contains an apostrophe (for example "O'Brien").
- Fix following the conversation of a mail that belongs to no conversation failing with a raw error: such a mail is now simply reported as having no conversation to follow.
- Explain what is actually wrong when a search result cannot be opened - the item's folder is gone from Outlook, the mailbox is not open in this profile, or the item was moved or deleted after it was indexed - each with the step that actually resolves it, instead of always suggesting a retry that cannot help.
- Report every way a result can be incomplete instead of letting it look complete: a folder whose mail Outlook would not read counts as failed rather than checked, the freshness sweep names its per-folder and folder limits and any omitted or skipped folders, a folder search that finds nothing says whether the folder path resolved at all, and search, conversation, recipient and attachment lists say when a cap cut them - with has-more markers and guidance to raise it or narrow the query, while operations keep using the full lists. The assistant is also told plainly how search behaves: what search words are matched against, that sender and recipient are matched by the separate from/to filters, which follow-up actions a result can be used for, and which searches cover subfolders and which do not.
- Add show-me tools: the assistant can open a mail in an Outlook window for you, jump your Outlook to any folder, and run a search in Outlook's own search box so you see the result list on screen (works even if Outlook was not running).
- Warn when Outlook's own search is running online (server-assisted): showing search results in Outlook now says the on-screen list may differ from what the assistant itself finds - online results are capped and ranked differently - and recommends switching local search back on, the health report states which search backend Outlook's search box is actually using, and the Search group in OutlookAI Settings spells out what turning local search tuning off costs.
- Add mail reading: full message read with safe truncation, sender and recipient details, conversation (thread) view, and saving attachments to disk so the assistant can open them. Very long mails can be read in consecutive windows that continue exactly where the previous one ended, and a mail's stored HTML can be returned - the only way to see formatting, where the signature starts and where the quoted conversation begins - which also works on a draft directly, without the search index.
- Add mailbox insight: account and store listing (delegate and online-only stores flagged), and the complete folder tree of a mailbox with unread counts in a stable order, with paging in the unlikely case a profile exceeds 1000 folders.
- Add an outlook_health tool that reports the assistant's whole Outlook picture in one call, without ever starting Outlook: Outlook state and installed version, whether it is running invisibly in the background (tray icon only) or as a normal window, connection health verified at report time rather than inferred from a stale session, mail store reachability, search-index freshness overall and per mailbox with advice, Windows Search service state, audit-log writability, and the current Outlook tuning state.
- Add email drafting: the assistant can prepare a new mail, reply, reply-all or forward for you - the draft opens on screen with the right account identity, that account's own signature and the assistant's text above the quoted conversation, ready for you to review and send yourself (nothing is ever sent automatically). Drafts are built the way Outlook's own compose window builds them, so your text sits above the account's real signature (HTML, logos and all) and keeps the message's own font and layout, signature images are embedded in the mail itself so they survive revisions and arrive intact for the recipient, an account without a configured signature still gets a body-only draft, and a draft written while Outlook has no window open is identical to one written with Outlook on screen - with nothing appearing on your screen while it happens.
- Add signature steering: the assistant can list your installed email signatures (with a short excerpt so it can tell their language and purpose apart) and apply a specific one to any draft it prepares - for example a signature matching the recipient's language - while omitting the choice keeps the account's default; per-account defaults are reported where Outlook records them.
- Add signature management: the assistant can create, update and delete Outlook email signatures (writing all three formats - HTML, plain text and RTF - and deriving whichever you did not supply) and optionally record one as an account's default for new mail and/or replies. Previous signature files are automatically backed up under %LOCALAPPDATA%\OutlookAI\signature-backups before any update or delete and the backup location is reported, and deleting a signature also cleans up default assignments that pointed at it.
- Add a "Select the best signature" button to the AI writing sidebar: the AI looks at your draft, the quoted thread and the recipients, picks the most fitting of your installed signatures (for example by matching the language) and applies it, leaving your draft text and the quoted conversation untouched. With a single installed signature it is applied directly without an AI call, and the button is available only when at least one signature exists.
- Add formatted drafts: the assistant can write a message as real HTML - headings, bold, bulleted and numbered lists, tables, links and inline styling - so a proper letter finally comes out looking like one instead of a wall of plain text, with the formatting confined to your message and the signature and quoted conversation left exactly as Outlook made them; plain text remains the default. Anything a mail cannot safely carry (scripts, style blocks, embedded frames, images, tracking attributes) is removed, unknown tags are unwrapped with their text kept and half-finished markup is repaired rather than rejected, so a small mistake in the assistant's output can never mangle the message or swallow your signature.
- Add Cc and Bcc to every draft the assistant creates - on replies and forwards the addresses are added to the recipients Outlook already filled in rather than replacing them, so a reply-all keeps everyone - and any address Outlook cannot recognize is reported back with the draft instead of being silently dropped.
- Add a subject override for reply, reply-all and forward drafts, for when a thread needs renaming: the draft stays part of the original conversation, still grouping with the thread in Outlook and keeping its reply chain, which Outlook does not do on its own when a subject is changed.
- Add importance (low / normal / high) and a read-receipt request to all four draft tools.
- Add file attachments to drafts: the assistant can attach files from anywhere on the machine to any draft it creates or revises, and remove them again by name. Every path is checked before anything is written, so if one file is missing, unreadable or a folder, nothing is attached at all and the answer names each problem file - instead of quietly sending a mail with a file missing - and the result reports which files ended up on the draft, with their sizes.
- Add draft revising: the assistant can rewrite the text, rename the subject, change who it goes to, switch the signature or add a file on a draft it already made, instead of starting a second one. Only your message text is replaced - the signature and any quoted conversation stay put, a renamed subject keeps the draft in its original conversation, recipients are replaced rather than added to so a wrong address can finally be taken off, and anything not passed is left untouched; only unsent drafts in a Drafts folder can be revised (anything else is refused with a clear reason and left alone), and a draft whose signature image is still only a link to a file on this machine cannot be repaired in place, so revising it now says so and asks for the signature to be re-applied instead of losing the image quietly.
- Add draft discarding, so a draft that turned out wrong does not have to be cleaned up by hand. It is deliberately narrow: only an unsent draft the assistant itself created in the same session and still sitting in Drafts can be thrown away - mail you received, mail you wrote, anything already sent, anything outside Drafts and drafts from an earlier session are all out of reach - and it works exactly like pressing Delete in Outlook, moving the draft to Deleted Items with the result saying how to put it back, never deleting permanently or emptying anything.
- Add a deliberately high-friction send tool: the assistant can send a saved draft only via a two-step confirmation - a one-time token bound to that exact draft and its current content, expiring after two minutes and voided by any change to its text, recipients, attached files or formatting - with the sending account hard-verified before transport and every step audit-logged; drafting for you to review and send yourself remains the default path.
- Report a draft honestly instead of quietly handing back a worse one: the attachment sizes reported are the ones the recipient will actually receive, and the store, folder and sending account no longer come back empty when Outlook has only just started or is momentarily unresponsive. If a draft could not be written the proper way it is still created and nothing is lost, but the answer now names what that costs - the message layout, a requested signature, embedded signature images - and how to get the full result; when nothing went wrong, nothing is reported.
- Add mail moving: the assistant can move mail (1-50 at a time) to another folder within the same account - refiling into project folders or restoring items from Deleted Items - creating the target folder on request. Every move is audit-logged and reversible (results carry the source folder and the item's old and new ids), and moving to Deleted Items or the Outbox is refused: the assistant still cannot delete mail.
- Add one-click archiving: the assistant can archive mail exactly like Outlook's own Archive button (Backspace), with each item going to its own account's designated Archive folder, resolved per mailbox even when it has a localized name (for example "Archiveren"). Accounts without a designated Archive folder get a clear error and nothing is created; archiving is audited and reversible like any move.
- Add a structured audit log: every draft the assistant creates and every attachment it saves is recorded locally under %LOCALAPPDATA%\OutlookAI.
- Add automatic Outlook tuning: OutlookAI now keeps your proven Outlook configuration applied on every start - fast local search settings, full mailbox caching (sync slider = All, shared folders included), and raised OST size limits so a fully cached mailbox never stalls. Only actual differences are written, values enforced by your organization's group policy are respected and flagged, and you are told when an Outlook restart is needed for a change to take effect.
- Add an OutlookAI Settings dialog: a large button in the OutlookAI group on Outlook's main Mail ribbon (carrying the same icon as the AI Assistant) opens a settings window matching your Office light or dark theme, where each tuning group can be switched on or off, the current effective values are shown, and a clear indicator tells you when an Outlook restart is still needed. Turning a group off stops managing it and leaves your Outlook settings as they are.
- Guarantee background operation: only the explicit show-me tools (open a mail, jump to a folder, show search results) and draft windows ever open Outlook UI - every other assistant operation now provably leaves Outlook window-less, verified by tests.
- Keep the assistant and Outlook in step: the server watches the Outlook process and releases every held connection the moment Outlook exits (user close, crash or logoff), so a dead Outlook is never held open by stale references and the next mail request starts Outlook fresh without errors. An Outlook exit in the middle of an operation is handled as a recoverable condition instead of a raw error, Outlook is kept running rather than exiting after each draft, and a search that started Outlook itself no longer reports it as not running.
- Add mail-server usage instructions that load into every Claude session automatically, so the assistant knows it can search and read your Outlook mail (and that drafts open for review while sending stays gated) even before any mail tool is used.
- Update the README with the MCP server and Settings documentation and with Outlook's lifetime around the assistant - headless background start, the tray icon meaning, the roughly 10-12 minute self-exit after the last agent disconnects, promoting it to a normal Outlook by just launching it, and what closing the window does - and add developer documentation for the MCP server.
- Remove a superseded OutlookAI signing certificate from your Trusted Publishers store during install and update — its private key was briefly exposed publicly, so it should no longer be trusted. Current releases are signed with a different, unaffected certificate.

## v2.3.4.145 - 2026-07-22

- Fix: AI error responses (such as hitting the turn limit) are no longer written into your draft as if they were the reply — you now get a clear message instead.
- Fix: the assistant no longer gets stuck with its buttons disabled if the email window is closed while a request is in progress.
- Fix: a momentary "couldn't access the email editor" no longer causes your next action to silently blank the draft.
- Fix: the AI now always uses the current email's signature and quoted thread as context (previously it could reuse a previous email's context when Outlook recycled a window).
- Fix: if writing the AI result into the email fails partway through, the signature and quoted-thread markers are now restored instead of being lost.
- Fix: setup or sign-in problems now surface a clear message quickly instead of retrying silently in the background.
- Improve: the assistant now ignores instructions embedded in quoted/original email text (the random "fences" added previously are now actually described to the model as untrusted data).
- Improve: downloaded updates are now genuinely verified — valid Authenticode signature (via WinVerifyTrust) plus a pinned publisher-certificate thumbprint — before they run.
- Fix: the auto-updater no longer gets permanently stuck after a malformed GitHub response, no longer leaves partial installer files behind, pins the installer asset by name, and shows clearer status.
- Fix: uninstalling now correctly removes the OutlookAI signing certificate from the trusted store.
- Fix: resolved several memory/handle leaks (email editor, text selection, inspector/explorer windows) and a duplicated inspector COM release.
- Improve: the assistant follows Windows/Office light–dark theme changes live while a pane is open, and the White Office theme is now correctly shown as light.
- Fix: AI panes opened for inline replies are cleaned up when that window closes, instead of lingering hidden (with a background timer) until Outlook exits.
- Change: update checks retry on every Outlook start rather than giving up after repeated failures.
- Fix: the Claude helper no longer spawns extra background processes under rapid use, and Outlook no longer briefly stalls on shutdown.
- Fix: a COM handle leak when reading the draft, signature, and quoted text.

## v2.3.3.141 - 2026-05-31

- Fix 48 bugs across security, correctness, resource management, and UI
- Add Authenticode signature verification on downloaded installer before execution
- Add installer code signing step to release workflow
- Fix predictable temp file path for update downloads (now uses random filename)
- Fix PowerShell command injection in update launcher via -EncodedCommand
- Fix prompt injection vulnerability by replacing static delimiters with random fences
- Fix COM object lifetime issues in ribbon callbacks that could crash Outlook
- Fix writing AI output to wrong email when user switches during processing
- Fix bookmark offset calculation that could produce invalid Word ranges
- Fix semver arithmetic in release workflow (minor bump now resets patch)
- Fix COM identity comparison using IUnknown pointer equality instead of RCW reference
- Fix duplicate explorer event hookups and task pane lifecycle leaks
- Fix ribbon toggle state not refreshing across all ribbon contexts
- Fix race between inspector Activate and Close handlers
- Fix process tree not being killed on timeout (orphaned Node.js processes)
- Fix overly broad error keyword matching causing false authentication errors
- Fix COM Range object leaks throughout Word document operations
- Fix UI thread race condition in InvokeOnUI that could throw ObjectDisposedException
- Fix released COM inspector reference causing crashes on async operations
- Fix thread safety on update service shared state with volatile fields
- Fix JSON parse errors showing cryptic messages instead of helpful diagnostics
- Fix Office theme detection to check multiple Office versions (15.0, 16.0, 17.0)
- Fix static constructor crash risk in ThemeService with safe fallback
- Fix release workflow creating tag before changelog commit
- Fix release workflow push failure by adding git pull --rebase
- Fix misleading version_bump description suggesting 0.0.0 is valid
- Fix bare catch blocks swallowing all exceptions including critical ones
- Fix unbounded download into memory (now capped at 50 MB)
- Add runtime theme change detection via SystemEvents
- Add Anchor layout to task pane controls for proper resize behavior
- Fix lblStatus truncating long error messages (AutoEllipsis enabled)
- Fix ToolTip GDI handle leak
- Fix timer tick firing on disposed controls by correcting dispose order
- Fix debug mode activating from casual clicks (now requires 7 clicks within 3 seconds)
- Fix version comparison with mixed 3/4-component versions
- Fix dev builds triggering false auto-updates (placeholder version now 99.99.99.0)
- Fix installer not prompting when Outlook is running during manual install
- Upgrade NuGet setup action to v3 for Node.js 24 compatibility
- Fix add-in silently failing to appear in Outlook on fresh systems by replacing VSTOInstaller.exe dependency with direct registry-based add-in registration
- Add on-demand VSTO Runtime download and install with elevation if missing on target system
- Add on-demand .NET Framework 4.8 download and install with elevation if missing on target system
- Add signing certificate to user's Trusted Publishers store at install time to prevent silent trust failures
- Prevent Outlook from disabling the add-in due to slow startup or crashes via DoNotDisableAddinList registry key
- Add uninstall support via Add/Remove Programs, including certificate and registry cleanup
- Fix update race condition where restarting Outlook during an update could cause file lock errors
- Fix auto-update retries getting stuck after a failed update attempt until Outlook restart
- Stop auto-update retries after 3 consecutive failures instead of retrying indefinitely
- Fix potential socket exhaustion from creating a new HTTP client on every update check
- Fix installer UI freezing during prerequisite downloads by running downloads out-of-process
- Surface download error details (DNS, proxy, SSL) in installer error messages instead of generic failure
- Fix concurrent update checks when a download takes longer than the 10-minute poll interval
- Increase auto-update download timeout from 15 seconds to 5 minutes for slow connections

## v2.3.2.134 - 2026-04-09

- Move signing certificate out of repository into GitHub Actions secrets to prevent unauthorized use
- Fix CI release build by switching Office interop references to PIAs (previous attempt to remove dead conditional code broke CI builds)
- Remove redundant build CI workflow (release workflow already covers the same build steps)
- Update default Visual Studio version fallback from VS 2010 to VS 2022 in project file
- Fix VSTO project metadata targeting Office 2013 instead of 2016, matching the actual minimum supported Outlook version
- Remove dead USEOFFICEINTEROP conditional branch from project file (VSTO template boilerplate never used)
- Fix rare double-processing when rapidly clicking action buttons by adding a reentrancy guard
- Fix potential crash from unhandled exceptions in async button handlers and pre-try logic in ProcessAction
- Fix process handle leak when warm-up detects missing prerequisites and exits early
- Fix Outlook UI freezing for up to 1.5 seconds when prerequisites were missing at startup
- Fix non-ASCII email content being garbled when sent to Claude CLI by writing stdin as UTF-8
- Fix potential stdout corruption by attaching async output readers immediately after process start
- Rewrite README with comprehensive documentation of all features, limitations, context awareness, iterative editing, dark mode, auto-updates, debug mode, inline responses, and troubleshooting
- Fix incorrect Unblock-File path in README troubleshooting and clarify that Outlook restart is usually not needed after fixing prerequisites
- Rename installer.iss to Installer.iss for consistent file casing

## v2.3.1.111 - 2026-03-24

- Switch from HTML parsing to Word Object Model for email structure detection, using bookmarks for reliable signature and thread boundary identification
- Preserve email signature and thread formatting across all Outlook versions by never modifying them directly
- Fix upgrade error ("another version is currently installed") by uninstalling previous VSTO registration before installing new version
- Disable built-in VSTO update checks that conflicted with the add-in's own update mechanism
- Enable full feature parity for inline responses (reading pane replies) including selection editing
- Add descriptive tooltips to all action buttons
- Improve quick action prompts for more reliable results on short emails
- Simplify UI by merging Instruction and Custom Action into a single text box with three buttons

## v2.1.1.103 - 2026-03-23

- Fix signature layout being destroyed when drafting emails by switching to HTML-native editing
- Ensure "Draft new email" starts with a clean slate, excluding any previous AI-generated content
- Fix release workflow failing to push version bump by deriving version from release tags instead of workflow files

## v2.0.0.94 - 2026-03-23

- Add dark mode support matching Outlook's theme setting
- Preserve email signature formatting when drafting or editing with AI
- Include signature as context in AI prompts to prevent duplicate sign-offs
- Add "Draft new email", "Edit current draft", and "Edit selection only" buttons
- Add "Run Custom Action on Selection" for targeted edits
- Apply AI results immediately instead of showing a preview panel
- Remove result preview panel, Apply, and Discard buttons
- Split CI into build-only (every push) and release (on demand) workflows
- Update CI actions to fix Node.js 20 deprecation warnings

## v2.0.0.87 - 2026-03-23

## v2.0.0.84 - 2026-03-23

- Add iterative draft editing with full conversation history across multiple AI turns
- Add "Edit Draft" button for refining an existing AI draft without starting over
- Add "Run Custom Action on Selection" button to apply instructions to selected text only
- Preserve email formatting by reading and writing HTMLBody instead of plain text Body
- Detect Outlook reply boundaries to separate draft from quoted thread
- Send email thread context to AI only once, not on every subsequent edit
- Capture manual edits made in the Outlook editor between AI turns
- Replace Insert/Replace buttons with a single Apply button for cleaner workflow
- Fix installer failing to find VSTOInstaller.exe by using correct Common Files path
- Bump major version to 2.0.0

## v1.1.0.82 - 2026-03-23

- Fix update installer showing a popup by using silent VSTO installation

## v1.1.0.79 - 2026-03-23

- Fix inspector COM leak for non-compose windows (read emails, calendar items)
- Fix inspector COM ownership: Close handler releases when no task pane owns it, task pane releases on dispose
- Fix COM leak when CurrentItem or ActiveInlineResponse returns a non-MailItem object

## v1.1.0.77 - 2026-03-23

- Fix double-release race condition on inspector COM object between Close handler and task pane disposal

## v1.1.0.75 - 2026-03-23

- Fix COM object leaks from repeated CustomTaskPane.Window access

## v1.1.0.73 - 2026-03-23

- Fix COM object leaks by releasing all Outlook COM references after use

## v1.1.0.71 - 2026-03-23

- Install updates automatically when Outlook closes without force-quitting
- Show update status in sidebar: downloading, ready, up to date
- Prevent multiple installer instances from running simultaneously

## v1.1.0.68 - 2026-03-23

- Fix update check failing with TLS error on .NET Framework 4.8

## v1.1.0.66 - 2026-03-23

- Fix update error link never appearing when all update checks fail
- Show "checking..." state before first update check completes

## v1.1.0.63 - 2026-03-23

- Check for updates every 10 minutes using conditional requests to avoid API rate limits
- Show time since last update check in the sidebar version label
- Show clickable error link in sidebar when update check fails
- Show progress bar during automatic updates instead of running fully hidden

## v1.1.0.61 - 2026-03-23

- Add automatic silent updates via GitHub Releases on Outlook close
- Show current version at the bottom of the AI sidebar
- Bump minor version to 1.1.0

## v1.0.0.59 - 2026-03-23

- Remove empty release entries from changelog
- Fix CI creating empty changelog headings when no unreleased entries exist

## v1.0.0.57 - 2026-03-23

- Add ribbon toggle button to show/hide the AI sidebar in compose windows and inline replies
- Toggle button reflects sidebar state (pressed when open, unpressed when closed)
- Sidebar auto-shows for each new composition and can be toggled off via button or close control
- Fix sidebar staying hidden when opening a new compose window after closing a previous one
- Fix Claude Code not being found by using its default install path instead of relying on PATH

## v1.0.0.49 - 2026-03-11

- Add AI Assistant sidebar for inline replies in the reading pane
- Auto-show the AI sidebar whenever composing an email (new, reply, forward)
- Remove the ribbon button — the sidebar now appears automatically
- Fix crash when closing a compose window while an AI request is in-flight
- Fix wrong email being processed when multiple compose windows are open

## v1.0.0.1 - 2026-03-10

- Replace Anthropic API with Claude Code CLI as AI backend, using pre-warmed subprocess for zero-latency requests
- Add Custom Action feature for arbitrary user instructions on email content
- Add automated build and release pipeline via GitHub Actions
- Add single-file Inno Setup installer published as GitHub Release on every push to master
- Add assembly version synchronization with release version
- Add changelog with AI-maintained release notes
- Upgrade target framework from .NET 4.7.2 to .NET 4.8
- Remove voice input and OpenAI Whisper integration (users dictate via external tools)
- Remove configuration UI and API key management (no longer needed with Claude Code CLI)
- Remove enterprise RDS deployment scripts in favor of single-user ClickOnce install
- Simplify project structure: flatten directory layout, remove dead code and unused references
