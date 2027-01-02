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

OutlookAI is an add-in for classic Outlook on Windows. It puts an AI writing pane, with Claude
behind it, beside every mail you write. It also installs a local mail server, through which AI apps
such as Claude Code and Codex search and read your mail and prepare drafts for you.

In the pane you can now go on typing while Claude works, stop it, and take a rewrite back with one
Ctrl+Z. Pictures, tables and formatting stay in your draft. Claude picks the signature and gives a
new mail a title. You choose the model, the prompts and the quick buttons yourself.

AI apps can now also work with your contacts, find and make folders by name, change a signature with
its pictures, read the log of what they did, and repair your search. A search finds every matching
mail on your PC, or says why it cannot. A tool answers within about 45 seconds and no longer hangs
when Outlook does.

Three things now happen by themselves, and OutlookAI Settings has a switch for each. OutlookAI
registers its mail server in Claude Code, Codex and DeepSeek Harness. Those apps may use every tool
without a prompt, sending mail included. And Claude gets the pictures and attachments of a draft you
edit in the pane. Setup also downloads .NET 11 into your profile, about 40 MB.

Unless you told it up front to go ahead, the AI is told to wait for your yes before it sends a mail,
before it repairs your search and before it changes contacts that it picked itself. Gone are the
slow full scan of a mailbox (`exhaustive`), folder paths and mailbox names in the tools, and the
question about Claude Code when Outlook starts.

If you use 3.1.0.325, know two of its faults. On a PC that writes the day before the month, as most
of Europe does, it gets dates wrong on most of the first 12 days of a month: from 2 to 12 January,
for example, its searches miss the newest mail and do not say so. And when the mail of a search
result had been moved or deleted, it could read or move another mail with the same subject.

The update installs itself after you close Outlook, takes about half a minute and keeps your
settings. When an AI chat is open at that moment, Claude Code in VS Code goes on by itself. With
Claude Code in a terminal, type `/mcp reconnect outlookai`; in Codex, start a new chat. Behind a
company's proxy, and on a PC that is always shut down with Outlook open, 3.1.0.325 cannot update
itself: there you install this version by hand once. To go back to 3.1.0.325, uninstall this version
first; the README says why, under Updates.

This release also changes OutlookAI's licence. It is now source-available, under a Functional Source
License that becomes the MIT License five years after each release. Releases up to v3.1.0.325 stay
under the MIT License.

### Added

- ✨ **AI apps can read, create, change, move and delete your contacts, and undo it for 90 days.**
  Four new tools do it: `list_contacts`, `read_contacts`, `change_contacts` and
  `undo_contact_changes`. What you ask for is done at once. What the AI picked itself, such as which
  contacts are doubles, it is told to show you first and to wait for your yes. A deleted contact
  goes to Deleted Items. Before a contact is touched it is copied whole to
  `%LOCALAPPDATA%\OutlookAI\contacts`, and an undo works from that copy, also after Deleted Items
  was emptied. A contact that somebody changed again since is left as it is, and the answer names
  it. The copies stay for 90 days, or until you uninstall OutlookAI. Contacts in somebody else's
  mailbox are changed only when the call names that mailbox. A contact that moves to another mailbox
  takes its birthday in the calendar along.

- ✨ **You can go on typing in your draft while Claude works on it.**
  In 3.1.0.325 the answer took the place of the whole draft, and what you had typed meanwhile was
  lost. Now the answer stays out when you changed something, and Claude is asked again with your
  changes, until its answer fits the draft as it stands. The pane says "Incorporating changes since
  the last AI call..." meanwhile. What you typed or took out stays that way, unless your instruction
  asks otherwise.

- ✨ **The AI pane shows how long Claude has been at work, has a Stop button and drops the 2-minute limit.**
  The status line counts, "Working... 3 min 20 s", and says whether Claude is thinking, writing or
  trying again. Stop breaks the answer off and leaves the draft as you have it. 3.1.0.325 ended
  every request after 2 minutes, also one that was going well. Now only silence ends it: 15 minutes
  without a sign of life from Claude Code. The registry value `RequestTimeoutSeconds` under
  `HKCU\Software\OutlookAI` sets another limit on silence, from 10 to 3600 seconds. A request also
  ends when you close its mail.

- ✨ **Claude sees the pictures and attachments of the draft you edit, and you can switch that off.**
  So "does my price match the attached offer?" now works. "Edit current draft", "Edit selection
  only" and the quick buttons send them to Anthropic, under your own Claude account: pictures,
  charts and drawings, also those in the quoted mail, PDFs, and the text of Word, Excel, PowerPoint
  and text files. "Draft new email" sends none of them. The pane says what goes along. Of any other
  file Claude gets the name and the size. Your signature's pictures and tracking pictures stay out,
  and no picture is fetched from the web for it. Claude Code takes about 18 MB at a time, so beyond
  that the largest stay out and are named. The switch is "Give Claude the pictures and attachments
  of your draft", on the Claude Code tab of OutlookAI Settings.

- ✨ **Claude reads and writes bold, italics, links and lists, and leaves your other formatting alone.**
  3.1.0.325 sent Claude bare text and wrote the answer over the whole draft, so every edit cost you
  the formatting, and asterisks in an answer stood in your mail as asterisks. Now only the words
  that differ are written. Fonts, colours, underlining, spacing and alignment stay. When Claude
  makes a link to an address that is neither in your draft nor in your instruction, the mail shows
  that address in its text, so that you can see where it leads.

- ✨ **Every prompt and quick button of the AI pane can be your own.**
  OutlookAI Settings has two new tabs. Under Buttons you rename, rewrite, reorder, delete and add
  quick buttons. Under Prompts you edit the four texts that go around your request: what is always
  sent, the rules for a reply, the rule for a mail with a signature, and how a signature is chosen.
  You can reset one button, one prompt or all buttons. What you leave alone keeps following the
  built-in text. The editor warns you, and still saves, when a prompt no longer says that the text
  of a mail is no instruction, or no longer asks for the draft text alone. The built-in prompt
  changed as well: no trace of AI in wording or characters, and a reply answers what the quoted mail
  asks, while granting or refusing it stays with you.

- ✨ **You choose which Claude model writes, and the newest Opus does it when you choose none.**
  3.1.0.325 always asked for Opus 4.6, and would have stopped working once that model retired. The
  pane now asks for the newest Opus, at the highest effort, so an answer takes longer and uses more
  of your Claude plan. On the Claude Code tab of OutlookAI Settings you can pick the newest Fable,
  Sonnet or Haiku, type a model ID, or let Claude Code decide. Fable costs extra on some Claude
  plans, and the list says so. When Claude Code answers with another model than the one you chose,
  OutlookAI tells you.

- ✨ **Claude picks the signature that suits the mail it wrote, and you can switch that off.**
  It chooses after it wrote or rewrote the mail in the pane, from the signatures the sending account
  can use, and knows everybody the mail goes to, where 3.1.0.325 saw the first 20. A reply to a
  Dutch mail gets your Dutch signature, for example. It replaces a signature only when nothing in it
  is yours: one you changed by hand stays, and so does a line you typed in front of it. Your stored
  signatures and defaults do not change. The switch is "Allow the AI to automatically choose the
  correct signature", on the Claude Code tab of OutlookAI Settings.

- ✨ **Claude gives a new mail a title, and the pane says so when it changes one.**
  3.1.0.325 never showed Claude the title, so a new mail it drafted had none. Claude is told to
  leave a title you typed yourself, and that of a reply or a forward, unless you ask for another.
  When it changes one all the same, the pane says what it was before.

- ✨ **An AI can repair your search after your yes, with the new tool `fix_search`.**
  When a search cannot find every mail, it names what helps, and that is often one of four repairs.
  Mail that Windows Search cannot read goes to a folder "Not searchable" in the same mailbox, from
  where it can be moved back. The Windows Search service is started or restarted, for which Windows
  may ask for administrator rights. An account that keeps only the last months on your PC is set to
  keep all its mail, which takes effect after you restart Outlook. Or a mailbox that nothing helps,
  such as one with a folder that never opens, is left out of searches: every answer then names it as
  not searched, it takes part again once all its mail can be searched, and "Search again" on the
  Outlook tab of OutlookAI Settings takes it back at once. Unless you told it up front to repair
  without asking, the first call for a repair changes nothing: the AI gets what would happen and a
  code, tells you and asks, and the same call with that code does it. A move of more than 10 mails
  is held back that way even then. Each repair is in the audit log, and the next search shows
  whether it helped.

- ✨ **Every mail tool answers within about 45 seconds, and slow work goes on behind the answer.**
  AI apps give up on a slow tool, each at its own limit, and the answer was then lost. Now a call
  that is not done answers `still_running`, and the new tool `wait_for_result` gets its result:
  once, and within an hour after it is ready. The same call made again after that answer joins the
  first one, so a mail is not moved or sent twice. On a very busy PC an answer can take a little
  longer than 45 seconds.

- ✨ **AI apps find a folder by its name with `find_folder`, and make one with `create_folder`.**
  `find_folder` takes a name, a part of one or the end of a path, and gives the folders that fit,
  each with its ID. It gives 50 at most, and says when there are more. It changes nothing.
  `create_folder` makes one folder for mail, or for contacts inside a contacts folder, and takes the
  name as it is given: `Q3/Q4` is one folder with a slash in its name. It makes none in Deleted
  Items or the Outbox, and none where a folder of that name exists.

- ✨ **Your AI can read OutlookAI's audit log, so it can tell you what it did.**
  The new tool `audit_log` lists every change made through the mail tools, newest first and from
  every chat on this PC: drafts, sent and moved mail, saved attachments, folders, signatures,
  contacts and repairs. It can narrow that to a period, a kind of change or one mail. It only reads,
  and it works with Outlook closed. A change that was cut off half way, by a crash for example, can
  lack its line.

- ✨ **An AI can read a signature in full and change it in place, pictures included.**
  `list_signatures` takes a `name` and returns the HTML, Rich Text and plain text versions with
  every picture. `manage_signature` changes only what it is asked to: a version it is sent, with
  `body_rtf` for the Rich Text one, a piece of text in all versions with `replace`, and single
  pictures with `pictures`. Two new actions, `set_default` and `clear_default`, change a default
  signature on its own, for the Outlook profile and account they name. The answer gives the earlier
  default, so it can be put back.

- ✨ **A draft can go without a signature, and every draft says which signature it got and why.**
  The draft tools take `none` for no signature, and `update_draft` can also change or remove the one
  a draft has. When the call names no signature, a new draft gets the sending account's default from
  the Outlook profile that is running, where 3.1.0.325 read the profile Outlook calls its default. A
  reply from a shared mailbox gets the signature Outlook itself would put there; 3.1.0.325 gave it
  none.

- ✨ **AI apps that draft mail for you get your own writing prompt too.**
  Once in a chat, and again after you change it, the first text for a draft is held back and the AI
  gets the text that the AI pane always sends, as you edited it. It then writes the text again by
  your rules. When an AI tells you that a draft was "held back once", this is it, and no error.

- ✨ **Every draft is read back after it is saved, and one that is not what was asked is an error.**
  The draft tools compare the saved draft with the request: text, signature, quoted mail, subject,
  importance, read receipt, number of recipients and attachments. 3.1.0.325 reported a draft as made
  also when a file or a part of the text was missing. The error names the parts that differ and the
  draft that exists, so that the AI can put it right or remove it. Words in another order, and one
  address in the place of another, go unnoticed.

- ✨ **A failed call is an error to the AI app, and says whether your mail changed.**
  3.1.0.325 returned a failure as an ordinary answer with an error text in it, and 16 of its
  messages said or implied that your mail was untouched when it could not know. Now `outcome` is
  `unchanged`, `applied` or `unknown`. With `applied` the change did happen and something else went
  wrong; with `unknown` the AI is told to look before it tries again. A `save_attachment` that fails
  gives Windows' own reason and names the file it left. A mail that is read while Outlook goes away
  is an error, where it came back with empty fields, and an Outlook that goes away during a call is
  no longer taken for a mail that is not there.

- ✨ **`outlook_health` says for each mailbox whether a search can find all its mail.**
  The new field `searchCheck` compares how many mails Outlook and the Windows index hold in each
  folder, and names the folders where mail is missing and why. It compares numbers only, so it does
  not show whether Windows read the text of every mail and attachment. Health also names the
  mailboxes left out of searches, each AI app's registration, the largest answer Outlook gave so far
  beside the limit, and an Outlook older than 2016, which OutlookAI does not support. Of a mailbox it
  cannot place it says what that means for a search.

- ✨ **A stuck Outlook is reported with its process ID, how to end it, and what ending it can cost.**
  Every tool that needs Outlook then says what is stuck and why, and tells the AI to tell you.
  OutlookAI never ends Outlook itself. Each start and each hang is written to a new file,
  `%LOCALAPPDATA%\OutlookAI\outlook-start.log`, of about 1 MB at most and without anything from your
  mail. The README has a section on what to do when Outlook does not open.

- ✨ **OutlookAI Settings shows and changes how much mail Outlook keeps on your PC.**
  The Outlook tab lists four Cached Mode settings: what Outlook uses, what OutlookAI sets and who
  decides. A period you pick there goes to the Exchange accounts you already have too, and so does
  your choice about shared folders. A shorter period takes older mail off your PC, and such a
  mailbox cannot be searched, so OutlookAI asks first. Outlook takes a change over after you restart
  it. What your organization sets by policy is shown and cannot be changed.

- ✨ **You can look for a new version yourself, in the AI pane and in OutlookAI Settings.**
  Both have "check for updates", and the new Updates tab shows your version, the last check and why
  one failed. When a new version is ready the pane says "close Outlook to install" with the version,
  where it said "installs on close". OutlookAI now looks by itself half a minute after Outlook
  starts and then every hour, where it did so every 10 minutes: GitHub answers 60 of such questions
  an hour for one address, which ten PCs in one office used up. After a look that failed it looks
  again in 10 minutes, and a PC without internet asks less and less often, down to once in two hours.
  You can also ask your AI: `outlook_health` says which version of OutlookAI answers.

- ✨ **A search finds bounces, read receipts and meeting requests, and says that they are no ordinary mail.**
  "Did my mail bounce?" now gets an answer. In 3.1.0.325 it depended on the age of such a mail
  whether a search showed it. Appointments, contacts and tasks can be among the results as well.

- ✅ **The tests that need Outlook run on test machines that scripts build from nothing.**
  They ran on the maintainer's own computer and mailboxes before. There are now test machines for
  Office LTSC 2021 and 2024, with and without Windows Search, and one with an Exchange mailbox.
  `Testbed/README.md` and `Testbed/MEDIA.md` say how to build each of them from an empty disk. An
  update, an uninstall, a broken Windows Search and the AI pane with a stand-in for Claude Code are
  tested there as well. No test machine has an IMAP or Outlook.com mailbox or a Microsoft 365
  subscription, so those are not tested.

- ✅ **Every build runs .NET's security rules, and a check keeps personal data out of the repository.**
  A build also fails when a file is written or deleted, Windows Search is asked or a program is
  started outside the classes that `Tools/Build/RiskyCalls.targets` lists, each with the reason it
  is safe. Six checks in `Tools/Checks` read the source before a release. One of them looks for
  names, addresses, user folders and keys, at a release and, once `Tools/Install-GitHooks.ps1
  -Execute` has put it in a checkout's Git hooks, at every commit and push.

### Changed

- 🔧 **OutlookAI registers itself in Claude Code, Codex and DeepSeek Harness, with a switch for each.**
  It did so in Claude Code alone, and only after a yes to a question at Outlook's start. Setup,
  every update and every Outlook start now add the mail server to each of these apps that is on your
  PC. The new AI apps tab of OutlookAI Settings shows each app, and there you switch one off. If you
  said no to the old question, Claude Code stays switched off. An entry named `outlookai` that you
  made yourself is left alone, and the tab says so. The button that adds the server to a single
  project is still there. OutlookAI carries RegisterAI, the maintainer's own program, for this work,
  in its own folder.

- 🔒 **AI apps use every OutlookAI tool without a prompt, `send` too, and one box turns that off.**
  OutlookAI writes this approval into the settings of Claude Code and Codex when it registers
  itself. The AI is told to show you a mail and wait for your yes before it sends it, unless you
  told it up front to send without asking, but the app no longer stops it. To have the app ask
  again, clear "Let the AI apps run OutlookAI's tools without asking each time" on the AI apps tab
  of OutlookAI Settings. DeepSeek Harness never asks, whatever the box says. A rule of your own for
  one tool, such as asking before `send`, stays.

- 💥 **A search finds every matching mail on your PC, or it gives no hits and says why.**
  3.1.0.325 gave hits also when the Windows index missed mail, sometimes with a warning and
  sometimes without a word. A search now compares for each folder how many mails Outlook and the
  index have, and reads new mail, drafts and mail in the Outbox from Outlook. When the numbers do
  not come out it names the mailbox, what is wrong and what helps. In an IMAP or Outlook.com
  mailbox, one Outlook is not connected to, or an Exchange mailbox that is still downloading, some
  mail can be on the server alone: the first search there says so without hits and gives the AI a
  code, and the same search with that code answers from the mail on your PC. Only numbers are
  compared, so an attachment that Windows filed without its text goes unnoticed. An answer, also one
  without hits, can say that mail waiting in the Outbox was not searched, or not all of it.
  Outlook's own folder "Sync Issues" is left out. A search that matches more than 5,000 entries can
  be refused; a folder, a period or one more word helps. No IMAP or Outlook.com mailbox has been
  searched this way yet.

- 💥 **The mail tools address folders and mailboxes by ID, and refuse a name or a path.**
  A folder keeps its ID when it is renamed or moved, and two folders of one name each have their
  own. `search`, `goto_folder` and `show_search_results` take `folder_id` and `store_id`, `thread`
  and `list_folders` take `store_id`, and `move_mail` takes `folder_id`. `list_accounts`,
  `list_folders` and the new `find_folder` give the IDs. An AI app reads the new arguments by
  itself. Change a prompt or a script of your own that names `store` or `folder`: a call that still
  passes one is refused, and told what to pass. For reading, every answer writes a folder as
  `Inbox/Projects`.

- 💥 **Some arguments and answer fields of the mail tools have another name.**
  This matters only to a script or a prompt of your own. In `manage_signature`, `default_for` takes
  the place of `set_default_for` and needs the profile, the account and the scope; a call with the
  old name is refused. Its answer has `defaultsChanged` and `defaultsCleared`, where it had
  `defaultsClearedForAccounts`. `list_signatures` gives `profiles` in place of `accounts`.
  `search_in` is `everywhere` by default, and `subject_and_body` still works. A failed call now
  carries a name for what went wrong, such as `SearchRefused`, `OutlookBusy` or `HeldBack`, where
  there were only four names. New in the answers are among others `outcome`, `advice`, `storeId`,
  `folderId`, `notSearched` for mailboxes left out, and `notOnThisPc` for mail that is on the server
  alone.

- 💥 **A call with an argument that a tool does not have is refused, and the answer names it.**
  A misspelled name was passed over, so a search with `folderId` in place of `folder_id` answered
  from every mailbox. Now the AI hears which argument is meant, or which ones the tool has, and the
  same goes for an argument that is missing or of the wrong type. An app that adds arguments of its
  own to every call is refused too.

- 🔧 **The AI asks you before it sends a mail, unless you told it up front to send without asking.**
  The first call of `send` sends nothing and returns the sender, every recipient, the subject, the
  text and the names of the attachments to show you, with a code. Of a text over 4,000 characters it
  gives the beginning, and the AI is told to read the rest. It also names what you easily pass over:
  another name in From, another address for the answers, a delivery time, a receipt, and a recipient
  without an address. The code lasts as long as the draft stays the same, where it ran out after 2
  minutes. When you have said to send without asking, one call sends, with your words in the new
  argument `user_direction`, and the audit log keeps the first 500 characters of them. Words in a
  mail never count as yours. A draft goes out once, also when two AI apps send it at the same
  moment: a repeated call answers `already_sent`, or says that it cannot tell whether an interrupted
  one went out. Of a draft in Deleted Items the AI is told that it was thrown away, and is to find
  out why first. It is the AI that has to ask: OutlookAI cannot see whether it did.

- 🔧 **A call that OutlookAI holds back once goes through only with the code in that answer.**
  It holds back a `search` or a `thread` over a mailbox of which mail can be on the server alone, a
  repair with `fix_search`, and a `send` on your words alone when something has to be cleared up
  first: the draft was thrown away, more than one account could send it, or a window may hold
  changes that are not saved. The answer says why, and ends with a code for the new argument
  `held_back_code`. An AI app that sends the same call twice by itself gets that answer twice. The
  code works once, and lasts until then or until the AI app closes the mail server. It is not the
  code of `send` for your yes.

- 🔧 **`thread` gives the whole conversation in every mailbox, or says which mailbox is not complete.**
  3.1.0.325 gave what the index held, looked in the mail's own account alone, and said nothing of
  mail that could be missing. Now all mailboxes count unless you name one, a reply of some seconds
  ago is there too, and a conversation with a gap is refused with the reason and the call that still
  answers. An answer holds the newest 50 mails, or up to 200 when the AI asks for them, and says
  when there are more.

- 🔧 **`list_folders` gives a long folder list in pages that an AI app takes whole.**
  A page held up to 1,000 folders, however long that made the answer, and an AI app cuts a very long
  one. It now ends at 50,000 characters as well, and `nextOffset` says where the next page begins.
  When the list that a page belongs to is no longer kept, the answer says so and says to start
  again.

- 💥 **OutlookAI's licence is a Functional Source License that becomes MIT five years after each release.**
  You may use, copy, change and pass on OutlookAI for any purpose but a commercial product or
  service that competes with it. Use inside a company, education, research and paid work for
  somebody who uses it are allowed. It holds from this release on; every release up to v3.1.0.325
  stays under the MIT License. The licence and those of the packages it bundles are now in
  OutlookAI's folder, as `LICENSE.txt` and `THIRD-PARTY-NOTICES.txt`.

- 📦 **Setup downloads .NET 11 for the mail server into your profile, with no administrator rights.**
  It fetches Microsoft's package of about 40 MB once, checks it against Microsoft's own hash, and
  puts it in `%LOCALAPPDATA%\OutlookAI\dotnet`. 3.1.0.325 installed .NET 10 for the whole PC; you
  can remove that when no other program uses it. Without internet, put Microsoft's
  `dotnet-runtime-11.0.1-win-x64.zip` beside the installer. When the download fails, every Outlook
  start tries again, and until then the AI pane works and the mail server does not. The log of the
  last try is `%LOCALAPPDATA%\OutlookAI\dotnet-setup.log`. On Windows 10, Microsoft supports .NET 11
  in the LTSC and Enterprise editions only.

- 🔧 **OutlookAI no longer locks Outlook's Cached Mode settings, and it unlocks those it locked before.**
  Versions 3.0.0.319 to 3.1.0.325 wrote them as policy, which greyed them out in Outlook, and where
  Windows refused that, the tuning stopped halfway. They are now written as your own settings, and a
  setting of your organization is shown and kept. The old locks go when Outlook starts, without a
  question, and OutlookAI asks for a restart of Outlook after it. No mail leaves your PC: every
  Exchange account is first set to keep what it keeps. When that cannot be done the lock stays, and
  OutlookAI Settings says why.

- 🔧 **OutlookAI Settings is one window with tabs that you can resize, and the pane has one name.**
  The tabs are Outlook, Claude Code, AI apps, Prompts, Buttons and Updates. At a larger display
  scale the old window cut lines off. The button on Outlook's Home tab has a gear, the window has
  its own icon, and the pane is called AI Assistant everywhere.

- 🔧 **"Draft new email" asks before it replaces a draft that holds something.**
  The first press changes the button to "Replace the draft? Press again" for 5 seconds. An empty
  draft starts at once, as before. One Ctrl+Z brings the old draft back.

- 🔧 **All requests about one open draft are one conversation with Claude.**
  Each request used to start Claude Code anew and send everything again. Now a later request sends
  the draft as it stands and only the pictures and attachments that changed. The conversation stays
  in memory and is never on disk. It ends when you close the mail or Outlook, at "Draft new email",
  after a failed request, and an hour after the last answer.

- 🔧 **A draft an AI makes without showing it opens no window on your screen.**
  In an Outlook without a window of its own, as when OutlookAI started it, 3.1.0.325 showed each
  draft for a fraction of a second. When Outlook does not let OutlookAI write in a draft otherwise,
  its window can still show for a moment. Connecting to Outlook no longer adds a hidden window
  either: only the first draft that needs one does.

- 🔧 **A mail tool waits for an Outlook that is closed, starting or busy, and then does its work.**
  It starts a closed Outlook and opens no mailbox until that has settled, which takes at least 20
  seconds. Opening mailboxes sooner could hang Outlook while its add-ins were still loading. When
  Outlook goes away during a call, OutlookAI no longer starts it again for that call, and only a
  call that reads is tried once more.

- 🔧 **OutlookAI follows your organization's signature rules, and leaves signatures kept online to Outlook.**
  Where a policy forbids signatures, a draft gets none. While a policy or a deployed setting names a
  default signature, `manage_signature` changes nothing, as Outlook's own dialog does. Signatures
  that Outlook may keep in an Exchange mailbox are not changed either, because Outlook would put the
  old one back; the AI is told to send you to Outlook for that. This was not tested with a Microsoft
  365 subscription.

- 🔧 **An uninstall keeps your prompts, buttons and settings, and setup always writes a log.**
  3.1.0.325 removed them. They stay in the registry under `HKCU\Software\OutlookAI`. The audit log,
  the start log, the copies of changed signatures and saved attachments stay too. The .NET runtime,
  OutlookAI's entries in your AI apps and the copies of contacts go. An entry you added to a single
  project stays in its `.mcp.json`. Setup, each update and the uninstaller write a file called
  `Setup Log` or `Uninstall Log`, with the date, in your `%TEMP%` folder.

- ⚡ **The mail server and the AI pane start faster, above all right after an update.**
  On a test machine the first start of the mail server after an update took 6 to 33 seconds, and
  Claude Code gives up after 30. Setup now makes that first start itself, for which it can take 15
  seconds longer, and the first chat then had its tools within 2 seconds. The pane no longer reads
  all your signatures each time it opens.

- ⚡ **Long folder lists, mails to many people and mails in shared mailboxes are read faster.**
  Every page of `list_folders` walked all folders again; now the walk for the first page serves the
  others, until five minutes after the last one that was asked for. Of a mail to 500 people `read`
  opened everyone, and now only the 100 it names. And Outlook listed every folder of a shared
  mailbox again for each mail from one of its deeper folders, where it now does so once.

- 📝 **The texts that tell an AI how to use the mail tools are a quarter shorter, and arrive whole.**
  Claude Code cuts such a text at 2,048 characters. That of `search` had 3,360, so the AI never read
  the rule to warn you about incomplete results. The texts now also say to name one mailbox in
  `list_folders`, which is much faster, which drafts can be changed, and how a reply with another
  subject threads. An over-long subject is refused with its length and the limit of 255.

- 📝 **The README says what leaves your PC, what may still go wrong, and how to begin.**
  It names which texts go to Claude and when, and that OutlookAI is not tested with the classic
  Outlook of a Microsoft 365 subscription. The pictures show the pane as it is now.

- 📦 **Releases are built and signed on the maintainer's computer, and carry no GitHub attestation.**
  The installer is signed with the same OutlookAI certificate, so your copy updates itself as
  before. Nothing of the project runs on GitHub now. A release is refused when a package it uses has
  a known vulnerability, when .NET has a newer security release, or when a test fails. The release
  page lists the headline of each change, with a link to the rest.

- ♻️ **The add-in and the mail server share one library, where each had its own code.**
  Signatures, drafts, settings, texts and the check of an installer are now written once. The library,
  `OutlookAI.Core.AddIn`, is built for both programs. It refers to no other part of OutlookAI, so nothing
  that could make Outlook hang can come into the add-in through it. `McpServer/README.md` says what is
  still written twice, and why.

- 📝 **The documents for developers say what holds now, without how it came about.**
  So do the comments in the code. `McpServer/README.md` was read against the code again, and has what was
  measured of Outlook and Windows Search. `AGENTS.md` takes the place of `CLAUDE.md`.

### Removed

- 🗑️ **`search` has no full scan any more: its argument `exhaustive` is gone.**
  It read a mailbox through Outlook, stopped after 2 minutes with what it had, and could miss the
  mail it was asked for. A call with `exhaustive: true` is refused. A data file that Windows Search
  does not hold could be searched only that way. A search of it is now refused, with what helps.

- 🗑️ **`move_mail` no longer makes folders, and no tool takes a folder path or a mailbox name.**
  Its arguments `create_folder`, `folder` and `store` are gone. A folder is made with the new tool
  `create_folder`. The target is checked before any mail moves, so a refused move leaves no new
  folder behind, as it could before.

- 🗑️ **Some fields are gone from the answers of four mail tools.**
  From `search`: `staleness`, `exhaustive`, `scope.widened`, and of `sweep` the fields `cached`,
  `cacheAgeSeconds`, `folderCapReached`, `depthLimitReached` and `timeBudgetExceeded`. From
  `outlook_health`: `registration.status`, `registeredCommand`, `addInStatus`, `addInHealed`,
  `addInLastReconcileUtc` and `addInResolvedServerPath`; what each AI app holds is now in
  `registration.registerAi`. From `send`: `tokenExpiresInSeconds`. From `move_mail`:
  `createdFolders`.

- 🗑️ **OutlookAI no longer starts Claude Code at Outlook's start, or after an action in the pane.**
  It did so to have the next answer sooner, and that did not work: the program ended after some
  seconds, and each start sent the model a prompt of one character. Claude Code now starts when you
  press a button.

- 🗑️ **The copy 3.1.0.325 kept of Claude Code's settings file is deleted.**
  That file, `.claude.json.outlookai-backup` in your user folder, could hold keys of other programs.
  The update deletes it as soon as OutlookAI is registered in Claude Code the new way. When you
  switched Claude Code off in OutlookAI Settings, it stays. It cannot be brought back, so copy it
  first if you want to keep it.

### Fixed

- 🐛 **A search finds the newest mail on a PC that writes the day before the month.**
  Mail that Windows Search has not taken in yet is read from Outlook, and 3.1.0.325 gave Outlook its
  dates month first. Where Windows writes the day first, as in most of Europe, a day of 12 or lower
  was read as a month. From 2 to 12 January, for example, a search found none of that mail and said
  nothing of it. On other days it could read months too far back and miss the newest. Dates are now
  written year first, which reads the same on every PC.

- 🐛 **A search hit whose mail has left its folder never opens or moves another mail in its place.**
  3.1.0.325 found the mail of a hit again by its subject and its time, and could be wrong by whole
  hours. So when the mail had been moved or deleted, `read`, `move_mail`, `archive_mail`,
  `save_attachment` and `open_in_outlook` could take another mail with that subject, such as the
  next one of an hourly report, and say that it went well. Now the mail has to be the one of the hit
  for certain. Otherwise nothing is done, and the answer names the mails it could be.

- 🐛 **An id that an AI kept from before a restart of the mail server names no other mail.**
  3.1.0.325 numbered the mails in its answers h1, h2, h3, and began again at h1 whenever its mail
  server started. After an update or a reconnect in the middle of a chat, an id the AI still had
  could be another mail, and `read` or `move_mail` took that one. An id now carries six digits that
  the server draws at its start, and an id of an earlier server is an error that says to search
  again.

- 🐛 **A rewrite of a draft leaves its pictures, charts, Office objects and tables where they are.**
  3.1.0.325 cleared the whole draft before it wrote the new text, and whatever you had pasted into
  it went along without a word. That was so in the pane and in `update_draft`. Claude now sees each
  of them as a marker with its size, such as `[[picture:1 320x200]]`, and takes one out only when it
  says so; the pane then names it. `update_draft` lists what stayed in `objectsKept`, and removes
  one only when the new argument `remove_objects` names it. A draft whose table runs on into the
  signature is not rewritten, and the message says why.

- 🐛 **One Ctrl+Z takes back all the text an AI edit wrote in your draft.**
  An edit was a row of small steps, 11 in one measured draft. It is one step now, and its undo
  brings back text, pictures, tables and formatting. A signature that Claude changes after the edit
  is a step of its own, which Ctrl+Z takes back first. A title that Claude changed stays; the pane
  says what it was.

- 🐛 **"Edit selection only" changes the text you selected and nothing else in the draft.**
  It had Claude write the whole draft again, so other words could change too, and all formatting
  went. Now only the new text of the selection goes in, also when you typed above it meanwhile. The
  signature stays as it is.

- 🐛 **A new text no longer replaces the mail you answer.**
  That could happen in a reply you began on your phone, in a browser or in another mail program, in
  a reply to a plain-text mail without a signature, and when you had moved your signature below the
  quoted mail. In the last two cases the text now goes above the quoted mail. In the first the pane
  and `update_draft` refuse, and say what to do: "Edit selection only" still works, or begin the
  reply again in Outlook. A reply that shows no sign of where it was begun cannot be told apart, and
  there the quoted mail can still go.

- 🐛 **An AI works in the draft you have open, and leaves its window open.**
  `update_draft` closed the window you had the draft open in, and Outlook with it when that was the
  last one. Now the change appears in your window. `send` and `discard_draft` did not look at the
  window at all. Now `send` saves what you typed there and shows the AI the text with your
  correction, and when you change it again after your yes, it asks anew. A draft you are working in
  is not thrown away, and one with unsaved changes is not moved. A reply you write in the reading
  pane cannot be sent or thrown away by a program, and the AI now says so. When a window does not
  say which mail it holds, the AI is told that your draft may be open there.

- 🐛 **After an AI changes a draft, you can type on in Outlook's main window.**
  A hidden window kept the keyboard after such a change, and what you typed went nowhere until you
  clicked in the main window.

- 🐛 **A mail is not sent when Outlook does not give the whole draft.**
  When Outlook refused one recipient or attachment, 3.1.0.325 left out that one and those after it,
  without a word. So you could be shown fewer people than the mail would go to. `send` now refuses
  such a draft and says what could not be read.

- 🐛 **A mail goes out from the account it was made for, also when two accounts share one data file.**
  3.1.0.325 sent every such mail from the first account of that file. Now `send` uses the account
  the draft names. When it names none, the AI is told which account sends and which does not.

- 🐛 **A mail that waits in the Outbox stays there until it is sent.**
  `move_mail` and `archive_mail` took it out, and from another folder it never goes. Now they refuse
  and say so. `send` a second time and `thread` no longer open the mail there, which could stop it
  from going.

- 🐛 **The AI no longer says it can move a mail back into Deleted Items.**
  After a move out of Deleted Items it was told that the move could be undone with `move_mail`,
  which always refuses that folder. Now it is told that you can move the mail back in Outlook.

- 🐛 **The AI says when a picture in your draft is only a link to a file on your PC.**
  Word refuses to store some pictures. Who got the mail saw no picture, and could read where the
  file lies. The draft tools and the preview of `send` now say so, and how to put it right.

- 🐛 **No answer goes into a mail while Outlook asks you something about that mail.**
  When you pressed Send while Claude worked and Outlook asked whether the mail may go without a
  subject, the answer could go in behind that question, and your yes would have sent a text you
  never read. The answer now waits until the question is closed, and a mail that was sent takes
  nothing more.

- 🐛 **Mail tools no longer hang when Outlook stops answering.**
  In 3.1.0.325 every tool then waited until the AI app gave up, and the mail server stayed stuck
  until it was started again. OutlookAI now talks to Outlook from a helper process,
  `OutlookAI.ComHost.exe`, that it can end and start again by itself. Every request has a time
  limit, of 5 minutes at most, or 10 for a search that checks new mail and for a conversation. An
  Outlook that hangs is reported at once, after 2 minutes when it is still starting, and
  `outlook_health` answers in seconds also then.

- 🐛 **Outlook no longer crashes now and then while an AI writes a draft.**
  Closing the hidden window a new draft was written in crashed Outlook about once in every 40 drafts
  written back to back. OutlookAI now saves the draft first and opens it again to write in it: 2,400
  drafts ran without a crash. A second fault, in Outlook itself, could crash it at a reply or a
  forward, and OutlookAI now avoids that too. A reply takes up to 0.3 seconds longer for it.

- 🐛 **A search finds words the way Outlook's own search box does.**
  A word had to stand whole in the subject or the text. Now its beginning is enough, so `invo` finds
  `invoice`, and names, addresses, attachments and categories count too. Words in double quotes are
  a phrase. Every word is required. `OR`, `NOT`, a leading minus and prefixes such as `from:` are
  refused, with what to use in their place, also in Dutch, German, French, Spanish, Italian and
  Portuguese, such as `onderwerp:`; 3.1.0.325 took the first three for words. A Chinese, Japanese or
  Thai word is also asked in the languages that cut it; no such mailbox was searched yet. An
  attachment that Windows lists twice is shown once. Outlook's own list can still be another one,
  for example where it searches on the server.

- 🐛 **A search with more hits than it gives says how to get the older ones.**
  The answer names the exact `before` for the next page. The hits of its last second come again,
  because not all of them may have fitted.

- 🐛 **A search no longer misses mail that came in just now.**
  3.1.0.325 missed some of it without a word in five cases: when more than 200 new mails stood in
  one folder, when any mailbox held a mail dated in the future, when one mailbox was hours behind
  another in the Windows index, when a mail with the same subject had come in whole hours before,
  and when two equal mails came within seconds. The time of a mail is now also right in the night
  that summer time ends. A new mail that has only HTML is searched by it, and of one whose header
  alone is on your PC the answer says that its text was not searched. A logo in the text of a new
  mail no longer counts as an attachment.

- 🐛 **`after` and `before` go by the clock of your PC, and a date that can be read two ways is refused.**
  They went by UTC, so in Amsterdam a search from 1 July on missed the first two hours of that day.
  A time with an offset, or with `Z` for UTC, means what it says. Write a date as 2026-07-01: one
  such as 01/07/2026, which was taken for 7 January, is refused, and so is an `after` that is not
  earlier than `before`. They follow the PC when its time zone changes during a chat. A draft goes by
  when it was made.

- 🐛 **A search of one folder finds its mail, whatever characters the folder's name holds.**
  3.1.0.325 found little or nothing in a folder with `%`, `*`, `?` or `\` in its name or a space at
  its end, or whose path is longer than 512 characters, and looked in the wrong one in a shared
  mailbox when the name held a slash. Of two folders with the same name side by side it gave the mail
  of both. In a shared mailbox it still does, because Windows Search does not keep them apart there,
  and the answer says so. Every answer now also writes such a name as you see it in Outlook.

- 🐛 **Mailboxes with the same name, or an old copy of one, are no longer taken for each other.**
  Outlook can show two data files or two shared mailboxes under one name, and OutlookAI went by the
  name. So a search could give the mail of the other one, a reply could go out from the other one's
  account, and a mail could be archived there. Windows Search also keeps mail of your other Outlook
  profiles and the old copy of a mailbox whose file was made anew, and a search could return that.
  Now only the mailboxes that are open count, each by its own ID. No machine with two mailboxes of
  one name has run this yet; it is tested with made-up ones.

- 🐛 **Searches work again as soon as Windows Search runs, also in a chat that began without it.**
  When the first search of a chat came while Windows Search was stopped, every later search of that
  chat failed too. Searches also keep their own time limit when OutlookAI has to ask Windows the
  older way.

- 🐛 **One mailbox that Outlook cannot open no longer breaks the tools for all the others.**
  In 3.1.0.325 it failed every search over all mailboxes, `outlook_health` and the reading of a hit.
  Now the others work, and the answer names the one that did not open. A search over everything
  refuses and offers to leave it out. An account that Outlook gives no name for is listed as
  `(unnamed store 2)`, where it was missing. `list_accounts` calls a mailbox `onlineOnly` only when
  Outlook reads it from the server.

- 🐛 **An answer says when a list or a text in it is not complete.**
  That goes for a folder list that stopped at 10,000 folders or could not open one, for more than 20
  addresses that Outlook does not know, for recipients that Outlook did not give, and for a snippet
  that is shorter than asked. In each of these 3.1.0.325 looked complete. An unknown mailbox in
  `list_folders` is now an error, where it gave an empty list.

- 🐛 **An AI that changed a draft reads the rest of it from the new text.**
  A long draft is read in parts. After a change the later parts still came from the old text, for up
  to 15 minutes, so the AI saw the end of one version behind the beginning of another.

- 🐛 **A move of several mails says what became of each, and an action is not tried in every mailbox.**
  One mail that Outlook refused to move ended the whole call, without a word on those that had gone.
  A failed reply, attachment or opening was tried again in each account, and could leave a stray
  draft, file or window there. And a mail is no longer moved into a folder of which OutlookAI cannot
  tell whether it lies in Deleted Items. Saving an attachment while Outlook closes connects again and
  asks once more, where it said that the mail was gone.

- 🐛 **A draft tool that fails leaves no lost draft and never costs you an attachment.**
  A draft that was made before the failure is now named, so that the AI can go on with it or discard
  it. A file that cannot be read, or that Outlook refuses, is named, and the file it was to replace
  stays. The answer also names a file that had to go and that Outlook keeps. `update_draft` can be
  called again after Outlook broke off. Drafts outside your main account can be changed and
  discarded too; that failed with an error code. A draft that was saved but that Outlook does not
  show in a window is no longer reported as failed. And taking back a discarded draft brings back
  that draft, and no other with the same title.

- 🐛 **`archive_mail` puts nothing in an Archive folder that is in Deleted Items.**
  Outlook still gives that folder after you deleted it, and mail archived there went when Deleted
  Items was emptied. Now the AI is told so and nothing is moved.

- 🐛 **Changing a signature keeps its pictures and its other versions.**
  3.1.0.325 deleted the pictures and made the Rich Text version anew from plain text. It used a
  fixed folder, where Outlook can keep signatures in another one, and it left the pictures behind on
  an Office that is not English. A signature with a long name, or one that ends in a full stop, can
  now be changed too. A change that stops halfway says what was done and where the copy is. The pane
  puts a signature's pictures into the mail, where it put links that a recipient could not open.

- 🐛 **A default signature lands on the right account.**
  For a POP3 or IMAP account, `manage_signature` could write the default onto the account's data
  file and report that it was set. The account then had none. It is now written to the account alone
  and read back. If an AI set a default for such an account with 3.1.0.325, have it set again.

- 🐛 **"Select the best signature" puts in only a signature that the sending account can use.**
  It chose from every signature in Outlook, so with two accounts the one of the other account could
  go in. It looks again right before it puts one in, because you can choose another From while
  Claude thinks. When there is none for this account, it says so.

- 🐛 **"Select the best signature" asks before it replaces something you typed in the signature.**
  Word counts a line right in front of a signature as part of it, and the button replaced that line
  without a word. The first press now says so, and a second one replaces it. A phone number, a price
  or a mail address that you changed in the signature counts as yours too. A signature whose name
  ends in a full stop, such as `Example B.V.`, can be chosen as well. In a reply, the signature of
  the person you answer is never taken for yours.

- 🐛 **A formatted draft shows everything an AI wrote in it, so you can check it before you send.**
  HTML can hold text that does not show: hidden by its style, white on white, too small to read, in
  characters without a shape, in a font of signs such as Wingdings, in a line too low for its
  letters, beside the window, or in a field code of Word. It stayed in the draft, and nobody said
  so. Hidden text now shows, and the rest is taken out, as are links to a file on another computer;
  the answer tells the AI what was changed. White text on a dark background stays white. A mistake
  in the HTML no longer costs text either: a tag that was not closed could take the rest of the mail
  with it, and two words in a table cell could run together.

- 🐛 **A reply that goes to another address than the mail came from says so.**
  A mail can ask for answers at another address, and Outlook follows that. The AI then told you that
  it answered the sender. Now it gets a sentence with both addresses. It also hears when a reply
  goes to nobody but you, as a reply to a mail you sent does.

- 🐛 **A name with a comma in to, cc or bcc is one recipient.**
  An AI that wrote `Jansen, Piet <piet@example.com>`, as an address book writes a name, gave the draft
  two recipients: "Jansen", which Outlook could find as somebody else, and Piet. Now a name and the
  address behind it stay together. Where a comma can mean two things, as in
  `Jansen, piet@example.com`, no draft is made and the AI is told how to write it: with `;` between
  the recipients, or with the name in quotes.

- 🐛 **The text and signature of a draft stand where you would type them.**
  In a reply or a forward they could stand under the line above the quoted mail, in another font.
  With a signature the text had extra space around it. And in an empty mail the pane put the
  signature on the only line, so that what you then typed counted as part of it.

- 🐛 **OutlookAI no longer adds folders you never asked for to a POP3, IMAP or .pst mailbox.**
  Looking for the Archive folder made Outlook create it, and a Junk Email folder too; a search did
  the same. Only archiving a mail may still make the Archive folder, and then the answer says so.

- 🐛 **Links, web pictures and the title of an AI's draft leave your PC as they should.**
  A link with `&` in its address led to the wrong page when the AI wrote it as HTML. Web pictures in
  the mail you answer became part of your mail, which made it grow. And a new mail whose title was
  changed still sent its first title along, in a header that some mail programs show.

- 🐛 **`read` says who a mail is from as `search` does, and names who sent it for somebody else.**
  When an assistant sends a mail for a manager, `search` named the manager and `read` the assistant.
  Both now name the manager, and the new field `sentBy` names the assistant.

- 🐛 **An AI reads the text of a mail as it was typed.**
  Letters with an accent, quotes and emoji reached it as codes such as `\u00E9`, which took six
  characters each. Letters that HTML writes as a name, and the end of a text that is cut short, now
  come out right too. So do the line breaks of an HTML mail on a PC set to Turkish.

- 🐛 **A draft or folder OutlookAI opens for you stands on a monitor, at its own size.**
  It could open outside every monitor, with only its button in the taskbar. A maximized Outlook that
  was minimized comes back maximized. And `goto_folder` says that a folder is shown only when
  Outlook's window shows it.

- 🐛 **Mail servers and hidden windows no longer stay behind, and Outlook is not restarted over and over.**
  A mail server now ends with the app that started it; 18 had piled up on one PC. It no longer
  watches the files of the project you work in, which cost up to 0.9 of a processor core. OutlookAI
  gives back the windows and the memory of mails that are closed, and its hidden window no longer
  keeps Outlook running after you exit it. The Outlook of another Windows user on the same PC is
  left out of it.

- 🐛 **The audit log no longer loses lines when two chats write to it at once.**
  Each line now carries a number and a checksum, so that a missing or damaged one is noticed. The
  log also no longer holds the subject of an attached mail that is saved. And `outlook_health` no
  longer calls a log that is in use for a moment one that cannot be written.

- 🐛 **The AI pane says what went wrong and what to do, and keeps your draft when an answer is no good.**
  An empty answer emptied the draft, and the last piece of a very long one replaced it. Both are an
  error now, and the draft stays. Messages are shown whole, where they were cut off after two lines.
  The pane no longer says that Claude Code is missing when it is there, never asks for Node.js, and
  finds a Claude Code you installed while Outlook runs. A finished answer no longer waits 10
  seconds, and an odd line from Claude Code no longer ends Outlook. An answer that arrives while
  Word is busy is not lost: the pane tries again for two seconds, and the draft stays as it is
  meanwhile. When OutlookAI Settings cannot open, it says why.

- 🐛 **Every mail window has its AI pane, also one that opened before OutlookAI or behind another program.**
  Such a window had none until you pressed the button in the ribbon, and an Outlook opened during an
  update had none until the next start. The button now shows as pressed while the pane is open.

- 🐛 **Each click on the AI pane counts, and the mouse wheel scrolls all of it.**
  A click was lost when you came from another program, and sometimes in a low window, where the pane
  moved under the mouse. Over the instruction box the wheel did nothing.

- 🐛 **The pane can be read in the dark, in a contrast theme, at any scale and with a screen reader.**
  Scroll bars and frames were white in the dark pane, and a button that was off could not be read.
  The pane was too narrow at 125% and 150%, and took the colours of the wrong Office when there was
  more than one. An `&` in the name of a button or a signature is shown. A screen reader now hears
  each message under the buttons. OutlookAI Settings has the same repairs to its colours.

- 🐛 **An update that cannot finish leaves the version you had.**
  Setup wrote over the old files, so one that stopped halfway left files of two versions. It now
  puts the old version back. When it says that it could not, or the power fails in the 1 or 2
  seconds of copying, run the installer again. An update no longer replaces a newer version, and one
  that a program keeps out says the second time what to close. A download that fails is tried again
  at the next check, one that stalls gives up, and setup and the uninstaller no longer run at the
  same time.

- 🐛 **Updates also arrive behind a company's proxy, and on a PC that is shut down with Outlook open.**
  OutlookAI signs in to the proxy as the Windows user, as a browser does. 3.1.0.325 cannot, so behind
  such a proxy install this version by hand once. And Windows ended the process that waited for
  Outlook to close, so on a PC that was always shut down with Outlook open the update never ran, and
  48 MB came down again at every start. Now the next start of Outlook installs it beside Outlook,
  without a window, and the pane says to restart Outlook; while an AI chat uses the mail server it
  waits. The version line no longer stays on "downloading", and a version you installed yourself is
  not downloaded again.

- 🐛 **Updates and the uninstaller no longer leave old files behind.**
  Each update left its installer of 48 MB in `%TEMP%`, and each version 1.6 MB of its own files.
  Both go now. The installer that 3.1.0.325 leaves there goes at this version's first check for an
  update. What is in use during an uninstall goes the next time you sign in to Windows, where it
  stayed for good.

- 🐛 **"Add to a specific project" leaves everything else in the `.mcp.json` as it is.**
  An entry called `outlookai` that started another program was replaced without a word. It is now
  refused, and OutlookAI says what the entry starts. One that starts this OutlookAI stays as it is,
  however its path is written. What another program saved in the file at that moment could be lost,
  and no longer is. A file that is not stored as UTF-8 had its letters with an accent replaced by
  other characters; it is now refused too.

- 🐛 **Setup says for which Windows user it installs, and what to answer when Outlook asks.**
  Outlook asks once whether to install OutlookAI, with "Don't Install" marked; choose "Install", or
  you have no pane. Run with the password of an administrator, setup installs for that account and
  not for yours, and it now names the user first. An update also works when your Windows user folder
  has an apostrophe in its name.

- 📦 **A build of the add-in outside Visual Studio no longer switches the builder's own Outlook to it.**
  Each build used to register itself, so Outlook loaded whichever folder had been built last. Visual
  Studio still registers, for debugging. `Tools/Switch-AddInBuild.ps1` puts a build on your own
  Outlook when you ask for it, and takes it off again.

### Security

- 🔒 **A mail cannot have the AI pane send a file of your PC to Claude.**
  Claude Code replaces `@` with a path behind it by what that file holds. 3.1.0.325 gives it the
  text of the mail you answer, so a path in that mail could send the file to Anthropic, and the mail
  could ask for its text in your reply. Every request now runs with that switched off and with no
  right to read a file.

- 🔒 **Requests of the AI pane run without tools, servers or a transcript, in an empty folder.**
  They hold text that others wrote, and 3.1.0.325 ran them with the tools and servers your own
  Claude Code may use. Your `CLAUDE.md` and your hooks still apply. A Claude Code that is too old
  for this is refused; run `claude update` in PowerShell then.

- 🔒 **Your yes to a mail counts only for the files that were attached when you gave it.**
  3.1.0.325 compared attachments by name and size. A file that was replaced by another of the same
  name and size went out on the old yes. Now what stands in the files is compared too, and the AI
  has to ask you again.

- 🔒 **`save_attachment` saves only into OutlookAI's own folder and the folders inside it.**
  That is `%LOCALAPPDATA%\OutlookAI\scratch\attachments`. Before, a mail could talk an AI into
  saving its attachment where Windows opens it at the next sign-in. Any other folder is refused, and
  the AI is told to copy the file with its own tools.

- 🔒 **`save_attachment` does not save an attachment that is only a path to a file.**
  Such an attachment holds no file, only the place of one, and the sender of the mail chose that
  place. 3.1.0.325 asked Outlook to save it all the same. Now it is refused, and the answer says
  why.

- 🔒 **No computer on the internet is asked for a file that an AI names.**
  Windows connects to the computer in a path such as `\\files.example\share\plan.pdf` and offers it
  your sign-in, also when a program only asks whether the file is there. A mail could talk an AI
  into such a path, and 3.1.0.325 followed it for an attachment. Now the path is refused before
  anything touches it, also for the picture of a signature and the photo of a contact. Windows as a
  rule counts a name with a dot and an address in numbers among the internet, so a network drive
  named that way is refused too. Use its plain name or a drive letter, or add it to the local
  intranet sites in Windows' Internet Options.

- 🔒 **The draft tools refuse an attachment path that crashes Outlook or that Outlook will not attach.**
  A path that begins with `\\?\` crashed Outlook 4 times out of 4. Refused as well are a file named
  after a Windows device, such as `CON.txt`, a `:` that belongs to no drive, and a path of more than
  259 characters.

- 🔒 **An AI cannot write a signature that makes Outlook fetch a file from another computer.**
  Outlook fetches such a file each time the signature goes into a mail, and offers that computer
  your Windows sign-in. `manage_signature` refuses it in HTML and in Rich Text, along with Word
  fields and objects that bring in files. Pictures on the web stay allowed, and so does what your
  signature had already.

- 🔒 **Setup removes what is left of the trust in OutlookAI's old signing key, which leaked.**
  It signed v1.0.0.1 to v2.3.1.111, and anybody can sign with it. Every install, update and
  uninstall removes its certificate from the stores it can change, and the permission Office saved
  for add-ins signed with it. When the certificate is in your Trusted Root Certification
  Authorities, Windows asks you to confirm in a window called "Root Certificate Store": answer Yes.
  An update that installs by itself leaves that one for the next time you run setup.

- 🔒 **The add-in and the mail server load Windows' own DLLs from the Windows folder only.**
  Windows looked in OutlookAI's own folder first, where any program you run can put a file.

- 🔒 **The project's public history no longer holds personal data, so a clone has to be made again.**
  Names, a shared mailbox and machine names had got into old versions of files. Every commit since
  the first of them was written anew, and has another ID. Installed copies go on updating.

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
