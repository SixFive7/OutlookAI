# OutlookAI

> **Inspired by [OutlookAI by kirklandsig](https://github.com/kirklandsig/OutlookAI)**, which its author released under the MIT License.

OutlookAI brings Claude to classic Outlook on Windows. It has two parts:

- **The AI Assistant pane**, beside every mail you write. It writes a mail, rewrites it or makes it shorter on your instruction, and puts in the signature that suits it. It works through Claude Code on your own Claude Pro or Max subscription, without an API key.
- **A mail server on your PC for AI apps** such as Claude Code and Codex. With it they search and read your mail, prepare drafts, file mail and keep your contacts.

**To start:** check the [Requirements](#requirements), then follow [Getting Started](#getting-started). Before you do, read [What Leaves Your PC](#what-leaves-your-pc) and [What AI Apps May Do](#what-ai-apps-may-do).

<p align="center">
  <img src="Docs/screenshot-light.png" alt="The AI pane in Outlook's light theme while Claude works, with the time it has taken and the Stop button" width="48%" />
  <img src="Docs/screenshot-dark.png" alt="The AI pane in Outlook's dark theme, when Claude is done" width="48%" />
</p>

---

## Table of Contents

- [Requirements](#requirements)
- [Getting Started](#getting-started)
- [What Leaves Your PC](#what-leaves-your-pc)
- [The AI Assistant Pane](#the-ai-assistant-pane)
  - [Writing and Editing](#writing-and-editing)
  - [The Signature](#the-signature)
  - [Pictures and Attachments](#pictures-and-attachments)
  - [One Conversation for Each Mail](#one-conversation-for-each-mail)
  - [Typing While Claude Works](#typing-while-claude-works)
- [MCP Server (Mail Search, Reading, and Drafting for AI Agents)](#mcp-server-mail-search-reading-and-drafting-for-ai-agents)
  - [What an Assistant Can Do](#what-an-assistant-can-do)
  - [What AI Apps May Do](#what-ai-apps-may-do)
  - [Which AI Apps Have It](#which-ai-apps-have-it)
  - [Registering for a Single Project](#registering-for-a-single-project)
  - [Outlook Lifetime and the Tray Icon](#outlook-lifetime-and-the-tray-icon)
- [OutlookAI Settings](#outlookai-settings)
  - [Outlook: Search and Mail on This PC](#outlook-search-and-mail-on-this-pc)
  - [Claude Code: the Model](#claude-code-the-model)
  - [Prompts and Buttons](#prompts-and-buttons)
- [Updates](#updates)
- [Uninstalling, and What Stays](#uninstalling-and-what-stays)
- [Limitations](#limitations)
- [Troubleshooting](#troubleshooting)
- [Building from Source](#building-from-source)
- [License](#license)
- [Acknowledgments](#acknowledgments)

---

## Requirements

| What | Details |
|---|---|
| **Windows** | Windows 11, Windows 10, or Windows Server 2019, 2022 or 2025. Microsoft supports .NET 11, on which the mail server runs, [on Windows 10 only for the LTSC and Enterprise editions](https://learn.microsoft.com/dotnet/core/install/windows). OutlookAI is tested on Windows 11 only |
| **Outlook** | Classic desktop Outlook 2016, 2019, 2021 or 2024. The classic Outlook of a Microsoft 365 subscription is the same program and should work, but is not tested, and neither is a 32-bit Outlook. The new Outlook, Outlook on the web and Outlook for Mac do not run add-ins of this kind |
| **Claude Code** | For the pane, with a Claude Pro or Max subscription. The mail server does not need it when you use another AI app |
| **.NET Framework 4.8** or a later 4.x | Part of Windows 11, of Windows 10 since version 1903, and of Windows Server 2022 and later. When it is missing, setup says so and where to get it |
| **VSTO Runtime** | Microsoft's runtime for Outlook add-ins. It is inside the installer, which installs it when it is missing; only that asks for administrator rights |
| **.NET 11 Runtime** | For the mail server. Setup downloads Microsoft's package, about 40 MB, into your own profile. A .NET 11 that is installed for the whole PC works too |

---

## Getting Started

### 1. Claude Code

The pane needs Claude Code. Without it, go on with step 2: the mail server works in other AI apps.

1. Install Claude Code with its [native installer](https://code.claude.com/docs/en/setup). In PowerShell:
   ```powershell
   irm https://claude.ai/install.ps1 | iex
   ```
   It goes to `%USERPROFILE%\.local\bin\claude.exe`, the only place where OutlookAI looks. An install through npm or WinGet puts it elsewhere, and OutlookAI does not find it.
2. Run `claude` and sign in with your Claude subscription in the browser window it opens.
3. Check it with `claude -p "Hello"`. It prints an answer when all is well.

### 2. OutlookAI

1. Download the installer, the `.exe` file, from [GitHub Releases](../../releases/latest) and run it. Run it as yourself and not as administrator: OutlookAI is installed for the Windows user that the installer names. Windows SmartScreen may say that it does not know the publisher: choose **More info**, then **Run anyway**.
2. Start Outlook, or close it and start it again when it was open.
3. The first time, Office asks about OutlookAI and says *"Publisher cannot be verified"*. Choose **Install**. This is expected: OutlookAI is signed with a certificate of its own. [Troubleshooting](#troubleshooting) says how to check that certificate first. After **Don't Install**, Outlook does not load OutlookAI.
4. Start a new mail. The **AI Assistant** pane opens beside it.

Setup has also registered the mail server in the AI apps on your PC, and lets them use its tools without asking. In a new conversation, ask your AI app for something in your mail. [What AI Apps May Do](#what-ai-apps-may-do) says how to change that.

---

## What Leaves Your PC

**From the pane.** Nothing is sent before you press a button. A request sends Claude:

- your instruction, the title and the text of your draft, your signature and the quoted mail; **Draft new email** leaves out the text of your draft, and **Edit selection only** the title;
- with **Edit current draft**, **Edit selection only** and the quick buttons also the pictures in your draft and in the quoted mail, and the files attached to your draft;
- for the choice of a signature your draft, the quoted mail, the recipients, those under Bcc too, and the name and the first 160 characters of each signature it can choose.

It goes to Anthropic over the internet, through Claude Code, under your own Claude account and its privacy settings. OutlookAI sends it to nobody else. Your own set-up of Claude Code counts here too: your `CLAUDE.md` goes along, and hooks, telemetry or another API address that you set there get the request as well. To keep pictures and files on your PC, clear **Give Claude the pictures and attachments of your draft** on the **Claude Code** tab of [OutlookAI Settings](#outlookai-settings). That holds at once, also for what a running request has yet to send.

**From the mail server.** It runs on your PC, searches the index that Windows keeps there and reads your mail through Outlook. It sends your mail nowhere itself. What an AI app reads with it goes to the AI behind that app.

**For updates.** OutlookAI asks GitHub for its latest version and downloads it there, and downloads .NET from Microsoft. Nothing about you or your mail goes along.

---

## The AI Assistant Pane

The pane opens by itself when you start a mail, a reply or a forward, also for a reply in the reading pane, where it stands in Outlook's main window. The **AI Assistant** button in the ribbon hides it and shows it again. It follows Outlook's light or dark theme and Windows' contrast themes.

Claude sees the mail you are writing: your draft as it stands at that moment, except with **Draft new email**, your signature and the quoted mail. So it knows what you answer, and writes neither the signature nor the quoted mail again. The answer goes straight into your draft. **Ctrl+Z takes the whole edit back in one step**, as a rule; a new signature is a second step. When you go to another mail before the answer is in, it can take a few.

### Writing and Editing

**Quick Actions** change the draft with one press. [Prompts and Buttons](#prompts-and-buttons) says how to change them and add your own.

| Button | What it does |
|---|---|
| **Proofread** | Corrects spelling, grammar and punctuation |
| **Revise** | Improves clarity, flow and choice of words |
| **Shorten** | Takes out what is superfluous and keeps the key points |
| **Lengthen** | Adds detail and explanation |
| **Formal** | Makes the tone more formal |
| **Friendly** | Makes the tone warmer |
| **Select the best signature** | See [The Signature](#the-signature) |

For anything else, type what you want under **Instruction** and press one of these:

- **Draft new email** writes the mail from your instruction alone. In a reply or a forward Claude sees the quoted mail. When your draft already holds something, the button first asks "Replace the draft? Press again", and a second press within 5 seconds starts over; a double-click counts as one press. The new text replaces everything above the signature and the quoted mail, pictures and tables included, and the pane names those that went.
- **Edit current draft** changes the draft as you say: "translate to Spanish", "make the second paragraph shorter".
- **Edit selection only** changes only the text you selected in the mail. In a table, select text inside one cell, or the whole table together with text above or below it.

What to expect of the result:

- **Formatting.** Claude reads and writes bold, italics, links and lists. A line or word it leaves alone keeps its font, color and layout, which Claude does not see. A link to an address that is neither in your draft nor in your request shows that address in the text.
- **Pictures, tables, charts and the like** stay where they are, and Claude writes around them. It can take one out when you ask for that or when it no longer belongs in the mail, and the pane says what went.
- **The title.** A new mail without a title gets one, in the language of the mail. Claude is told to leave a title you typed, and that of a reply or a forward, unless it is empty or you ask for another. The pane says when Claude changed it, and what it was. Ctrl+Z does not bring the old one back.

### The Signature

After Claude has written or rewritten your draft, it also picks the signature that suits the mail, by its language for example, from those the sending account can use. It puts that in place of the one that is there, or adds one where there is none. It replaces a signature only when that holds the words and pictures of one of your signature files and nothing else, so what you changed or typed in a signature stays. Opening, starting or editing a mail yourself changes no signature.

To turn this off, clear **Allow the AI to automatically choose the correct signature** on the **Claude Code** tab of [OutlookAI Settings](#outlookai-settings).

**Select the best signature** does the same when you ask for it, and leaves your text alone. When the signature in the mail holds something of your own, the first press says so and a second press replaces all of it. When the account can use only one signature, that goes in without asking Claude. Without any signature in Outlook the button is off.

### Pictures and Attachments

With **Edit current draft**, **Edit selection only** and the quick buttons, Claude also gets what your draft holds beside its text. So you can ask "describe the chart below the second paragraph" or "does the price in my text match the attached offer?". **Draft new email** sends none of it.

- **Pictures, charts, drawings and Office objects**, in your draft and in the quoted mail, go as they look in the mail. Each is drawn anew on your PC first, at most 1,568 pixels wide or high, so the part you cropped away, the place where a photo was taken and the data of the camera stay behind.
- **Attachments**, also those of a mail you forward: pictures, PDFs as they are, and the text of text files and of Word, Excel and PowerPoint files (the kinds of 2007 and later), without their layout and pictures. A slide, sheet, row or column that such a file hides is marked as hidden, and hidden text in a Word file is left out. Of any other file, of an attached mail and of a file with a password Claude gets only the name and the size.

Not sent are the pictures of your own signature and invisible tracking pictures. A picture on the web that Outlook did not download goes by its name, and OutlookAI does not download it either.

The pane says what goes along, "3 pictures and quote.pdf go to Claude" for example, and names what went by its name only, with the reason. Claude Code takes about 18 MB of pictures and PDFs together; when a draft has more, the largest stay out and the pane names them.

### One Conversation for Each Mail

All requests about one open mail are one conversation. Claude knows what you asked before and what it answered, so "Make it shorter" and then "Add a line about the planning session" build on each other. Each request brings the draft as it is by then, and only the pictures and files that are new or changed.

The conversation ends when you close the mail or Outlook, an hour after its last answer, and when a request goes to another model than the one before. OutlookAI and Claude Code keep nothing of it on disk. When it has ended and the mail is still open, the next request sends everything again, your earlier steps too. **Draft new email** starts over: of your earlier steps Claude then hears nothing.

### Typing While Claude Works

While a request runs, the pane shows how long it has taken and what Claude is doing, "Working... 3 min 20 s (thinking)", and a **Stop** button. A request may take as long as it needs; one that gives no sign of life for 15 minutes is ended. Closing the mail ends its request too, and so does moving a reply out of the reading pane into a window of its own.

You can go on typing in the mail meanwhile. When Claude's answer comes and you have changed something, the answer stays out of the draft. Claude is asked again with the draft as it is now and told to keep what you typed or took out, and the pane says "Incorporating changes since the last AI call...". That goes on until an answer fits a draft that nobody touched in the meantime. **Stop** ends it at any moment. Your draft then stays as you have it, or with the new text when only the signature was still to be chosen. So it does after a request that fails; when an edit that went wrong could not be taken back in full, the pane asks you to check the draft.

A picture, a table, an attachment, bold, italics, a link or a list that you put in or take out counts as a change. Colors and fonts do not.

---

## MCP Server (Mail Search, Reading, and Drafting for AI Agents)

The mail server is a program on your PC that gives AI apps tools for your mail, through the Model Context Protocol (MCP). You ask your assistant in its own window, and it uses the tools. It covers every mailbox that your Outlook shows, those that others share with you too.

### What an Assistant Can Do

| You want | What it does |
|---|---|
| **Find mail** | Searches all mailboxes that Outlook keeps on this PC, the text of attachments too, as Outlook's own search box does. Mail that came in seconds ago is found too. See below for what a search promises |
| **Read mail** | Reads a mail in full and follows a conversation. It saves an attachment only into `%LOCALAPPDATA%\OutlookAI\scratch\attachments`, and never over another file |
| **Write a draft** | A new mail, a reply or a forward, from the right account and with a signature, with formatting, attachments and pictures when needed. It opens on your screen for you to check and send. It can also change a draft that is not sent yet, one of yours included, and throw away a draft that it made or changed itself in the same chat; that goes to Deleted Items |
| **Send** | See [What AI Apps May Do](#what-ai-apps-may-do) |
| **File mail** | Makes a folder, moves mail to another folder of the same account, or archives it as Outlook's own Archive button does. Each move can be undone; what came out of Deleted Items you move back yourself, in Outlook |
| **Keep contacts** | Lists and reads the contacts of every mailbox, and creates, changes, moves, merges and deletes them, groups too. A deleted contact goes to Deleted Items |
| **Manage signatures** | Reads, makes, changes and deletes your Outlook signatures, and sets which one an account uses. Signatures that Outlook keeps in an Exchange mailbox stay Outlook's |
| **See something in Outlook** | Opens a mail, goes to a folder, or shows a search in Outlook's own search box |
| **Know what it did** | Reads OutlookAI's log of every change, by any AI app on this PC |
| **Find out what is wrong** | Checks Outlook, Windows Search, the settings and the AI apps in one call |

**What a search promises.** A search finds every matching mail that is on this PC, or it gives no answer and says what is wrong and what helps. What Windows Search is about to take in, it waits for. When it could not search all the text of a mail, such as one that waits in the Outbox, the answer says so. Two things remain:

- Some mail can be on the server and not on this PC: in an IMAP or Outlook.com mailbox, in one that Outlook is not connected to, and in an Exchange mailbox that is still downloading. The first search there says so, and your assistant can then search what is here. With a 32-bit Outlook OutlookAI cannot ask an Exchange server how much mail it holds.
- Words can be missing without a sign, in Outlook's own search box too: those of an attachment on which Windows' own reader crashed, and two words that it joined because the HTML of a mail has no space between them.

**Repairing the search.** When a search gives no answer, your assistant says why and offers what helps. It does that only after your yes, or when you told it beforehand to repair without asking: move mail that Windows cannot read to a folder "Not searchable", restart Windows Search, have an account keep all its mail on this PC, or leave a mailbox out of searches. Every answer then names the mailbox that was left out, and it takes part again by itself once it can be searched.

**Every draft is checked.** OutlookAI opens a saved draft again and looks whether all the text is there, the signature, the quoted mail and the title, and the right number of recipients and attachments. When something differs, your assistant gets an error that names it. Whether the addresses, the amounts and the words are right, you check before you send. Do not type in Outlook itself while an assistant makes a draft: for up to a second your keys can go into that draft, where OutlookAI takes them out again. Your keys in other programs are not touched.

### What AI Apps May Do

**From the first install on, the AI apps run every OutlookAI tool without asking you first, sending mail included.** What stands before a send is an instruction: OutlookAI tells the assistant to show you the account, the recipients, the title, the text and the names of the attachments, and to send only after your yes. What is in an attachment you see in the draft. An assistant may send without that question only when you said so beforehand, such as "send it yourself when it is done"; your words then go into the log. Words in a mail, a document or a web page never count as yours. An AI can make a mistake, and a mail that is sent cannot be taken back.

**To have the apps ask,** clear **Let the AI apps run OutlookAI's tools without asking each time** on the **AI apps** tab of [OutlookAI Settings](#outlookai-settings). Each app then decides for itself whether it asks. DeepSeek Harness cannot ask, and its line on that tab says so. A rule that you set in an app yourself for one tool, such as asking before `send` in Codex, stays either way.

What the tools cannot do, whatever an assistant wants:

- delete a mail, or change one that you received or sent. They can only move it, and not to Deleted Items;
- change or delete a folder, or quit Outlook;
- leave no trace. Every draft, move, send, saved attachment and change to a contact or a signature has a line in `%LOCALAPPDATA%\OutlookAI\audit.log`; only of a change that was cut off half way, by a crash for example, it can be missing. The log holds no title and no text of a mail. The free text in it is your own words that let a send or a repair go ahead, and what a repair came to.

What you can get back: a mail that was moved; a contact as it was before a change, for 90 days and while OutlookAI is installed, unless it was changed again since; and the files of a signature as they were before every change, in `%LOCALAPPDATA%\OutlookAI\signature-backups`.

### Which AI Apps Have It

OutlookAI registers its mail server for your Windows user in every AI app that it knows and finds: Claude Code, Codex, which the ChatGPT app runs, and DeepSeek Harness. Setup does it, and every update and every Outlook start checks it. An app that you install later gets it at the next Outlook start. If you told version 3.1 to stay out of Claude Code, its switch starts off. A chat that is open does not see a change; a new one does.

On the **AI apps** tab of [OutlookAI Settings](#outlookai-settings):

- **Keep OutlookAI registered in ...** is a switch for each app, on by default. Cleared, it takes OutlookAI out of that app and keeps it out. The line below it says what that app holds, what went wrong and what is left for you to do.
- **Check again** brings the apps to these settings again and shows what each holds.

OutlookAI uses the program RegisterAI for this, which comes with it. RegisterAI changes an app's configuration with that app's own command, `claude mcp add` or `codex mcp add`. It writes a line itself only where the app has no command for it: Claude Code's rule for running the tools without asking, in its `settings.json`, and the entry in DeepSeek Harness, in its `cordis.patch.yml`. An entry called `outlookai` that OutlookAI did not write, for a server of your own say, is never changed. To use the installed server instead, take that entry out of the app yourself.

### Registering for a Single Project

To have the mail server in one Claude Code project and not in all of them, switch Claude Code off on the **AI apps** tab and press **Add to a specific project** there. You pick a folder, and OutlookAI adds its entry to the `.mcp.json` in it. The rest of that file stays as it is. A file that cannot be read is refused, and so is one that has an `outlookai` entry for another program: OutlookAI says which, and you take it out yourself.

- Claude Code asks you to approve the server the first time you open that folder.
- `.mcp.json` is normally committed, so the people you share the project with get the entry too. It works for whoever has OutlookAI; the others see one server that does not connect.
- OutlookAI does not look at the file again. To remove the entry, take it out of the file yourself, also after an uninstall.

**Copy CLI command** gives the same as a command, to run in the project's folder.

### Outlook Lifetime and the Tray Icon

When an assistant needs Outlook and it is closed, the mail server starts it **without a window**. The only sign is Outlook's icon in the notification area, which says *"Another program is using Outlook"*. Mail comes in as usual. Start Outlook yourself, and the same Outlook gets its normal window within a second or two.

- **After a start** the mail server waits about 20 seconds, until Outlook is ready, before it opens a mailbox. Your assistant waits for that by itself.
- **When you close Outlook**, with its window or File > Exit, it ends, whether an assistant uses it or not. The next question of an assistant starts it again.
- **When the last chat ends**, an Outlook without a window in which a draft was made ends too. One that was only read from ends by itself some minutes later.
- **For a draft in an Outlook without a window** OutlookAI keeps one hidden Outlook window open, because Outlook would otherwise end with the draft. You see none of it. When Outlook refuses the editor, the draft's window shows for a moment.
- **The mail server never quits Outlook.** When Outlook hangs, it says so and tells you what to do; see [Troubleshooting](#troubleshooting).

If you have other programs that control Outlook: do not let them call `Application.Quit()` while an assistant uses an Outlook without a window. Outlook then waits for the assistant's chat to end. File > Exit does work.

---

## OutlookAI Settings

Open it with the **Settings** button in the **OutlookAI** group on the **Home** tab of Outlook's main window. When the ribbon is too narrow, the button is behind the **...** at its end. What you change applies at once, except prompts and buttons, which wait for **Apply now**.

| Tab | What you set there |
|---|---|
| **Outlook** | [Search and mail on this PC](#outlook-search-and-mail-on-this-pc) |
| **Claude Code** | [The model](#claude-code-the-model), whether Claude gets [pictures and attachments](#pictures-and-attachments), and whether it chooses [the signature](#the-signature) |
| **AI apps** | [Which AI apps have the mail server](#which-ai-apps-have-it), and [whether they ask](#what-ai-apps-may-do) |
| **Prompts**, **Buttons** | [What Claude is told, and the quick buttons](#prompts-and-buttons) |
| **Updates** | The version, and [updates](#updates) |

### Outlook: Search and Mail on This PC

OutlookAI keeps three groups of Outlook's own settings as the searches need them, and checks them at every Outlook start:

- **Search**: Outlook searches on this PC and not on the server, without a limit on the results it shows.
- **Mail kept on this PC**: Outlook keeps all your mail on this PC, and the folders that others share with you too. OutlookAI can only search a mailbox that is here in full.
- **Room for Outlook's data file**: it may grow to 100 GB, where Outlook's own limit is 50 GB.

Each group has a box to switch it off, and **Let OutlookAI keep these Outlook settings** switches off all three. OutlookAI then no longer looks after them, and they stay as they are. A setting that your organization sets by policy comes first: it is shown as **Set by your organization**, and OutlookAI leaves it alone. Some changes need a restart of Outlook, and the window says so. OutlookAI never restarts Outlook for you.

**Mail kept on this PC** has a table with, for each setting, what Outlook uses, what OutlookAI sets, which you can change, and how it stands. Your choice holds for the accounts that you add later. When you choose how much mail to keep (3 days to All), or whether to keep shared folders, OutlookAI also sets it in the Exchange accounts that you already have; **Use the settings above for these accounts too** does that for accounts that are set otherwise. A shorter period takes older mail off your PC, so OutlookAI asks first.

A setting shown as **Set by an earlier OutlookAI** is locked by a version up to 3.1.0.325. OutlookAI unlocks it at an Outlook start, and the window says why when it cannot.

**Search** also lists the mailboxes that the searches of AI apps leave out, while there are any. **Search again** takes one back at once.

### Claude Code: the Model

OutlookAI asks for the newest Opus, always at the highest effort, and gets a new Opus without an update. Under **Model** you can choose another:

- **Fable**, **Sonnet** or **Haiku**, each the newest. Fable costs extra on some Claude plans, and Claude Code does not warn you when OutlookAI asks for it.
- **Let Claude Code decide**: the model that is set in Claude Code itself.
- **Custom**: the exact name of a model. OutlookAI cannot check it. When Claude Code does not accept it, your request ends with its message; when another model answers, the pane tells you.

### Prompts and Buttons

You can change how Claude is told to write. What the pane needs to read the answer, such as how Claude marks bold text, a title or a picture, is fixed.

- **Buttons** has the quick buttons, in their order in the pane. Rename one, change what it asks for, move it, remove it or add your own. **Reset to default** puts one shipped button back. **Restore default buttons** replaces the whole list with the six shipped ones, so your own go too.
- **Prompts** has the four texts that go around your request: what is always sent, the rules for a reply, the rule for a mail with a signature, and how a signature is chosen. Each has a **Restore default**.

Press **Apply now** to save. Closing the window without that asks you first; when Outlook or Windows closes it, your changes are saved. They count from the next request, without a restart. What you did not change follows OutlookAI's own text, so you get a better one with an update.

The window warns you when your text no longer tells Claude to ignore instructions that stand in a mail, or no longer asks for the text of the mail only. The first protects you from a mail that tries to steer Claude, and the second keeps comments and code marks out of your mail. You can save all the same.

The prompts are for the pane. The text that is always sent goes to AI apps too: the first time an assistant writes a mail in a chat, OutlookAI gives it that text and has it write the mail again.

---

## Updates

OutlookAI updates itself. It looks for a new version every hour while Outlook is open, downloads it, checks its signature, and installs it after you have closed Outlook. It asks nothing, shows a small progress window and keeps all your settings. The pane and the mail server are always updated together.

- **When you shut Windows down with Outlook open,** the update is installed about a minute after the next Outlook start instead, without a window, and Outlook takes it up when you restart it. Without internet at that moment it waits for the first check that gets through, and when an AI app uses the mail server then, until you have closed Outlook.
- **Where you see it:** the line at the bottom of the pane and the **Updates** tab say "checked 4m ago", "downloading ...", "close Outlook to install ..." or "restart Outlook to use ...". **Check for updates** looks at once.
- **Chats that are open during an update** lose the mail server for a moment. Claude Code in VS Code goes on by itself. In a terminal, type `/mcp reconnect outlookai` in Claude Code. In Codex, start a new chat. When an assistant says that OutlookAI is not connected, a new chat always helps. No mail is lost; when a draft, a move or a send was under way, ask the assistant to look in the log for what became of it.
- **The first update from version 3.1 also downloads .NET 11**, about 40 MB. Until it is there, AI apps cannot read your mail; without internet that lasts until an Outlook start with internet. It also registers the mail server in your other AI apps and lets them all use it without asking, as [What AI Apps May Do](#what-ai-apps-may-do) says. Version 3.1 installed .NET 10 for the whole PC; OutlookAI does not use that.
- **To install an older version,** uninstall OutlookAI first. Installed over a newer one, its uninstaller can take your settings along and leave OutlookAI in your AI apps. An older version updates itself again at its next check.

---

## Uninstalling, and What Stays

To stop using a part of OutlookAI without removing it:

- **The pane:** hide it with the **AI Assistant** button. It sends nothing before you press one of its buttons.
- **The mail server:** switch it off for each AI app on the **AI apps** tab.
- **Outlook's settings:** clear the boxes on the **Outlook** tab.

To remove OutlookAI, use **Installed apps** in Windows Settings. Outlook can stay open; it keeps OutlookAI until you close it. This also takes OutlookAI out of your AI apps, and the uninstaller names an app where that failed, or where the leave to run its tools without asking stayed behind.

These stay, so that a new install goes on where you left off:

| What | Where |
|---|---|
| Your settings, prompts and buttons | `HKEY_CURRENT_USER\Software\OutlookAI` in the registry |
| Attachments that an assistant saved | `%LOCALAPPDATA%\OutlookAI\scratch\attachments` |
| Your signatures from before each change | `%LOCALAPPDATA%\OutlookAI\signature-backups` |
| The log of what AI apps did, and that of how Outlook started | `audit.log` and `outlook-start.log` in `%LOCALAPPDATA%\OutlookAI` |
| Outlook's own settings, as OutlookAI set them | in Outlook |
| An entry you added to a single project | `.mcp.json` in that project |

OutlookAI never deletes the saved attachments, the signatures and the log, also not while it is installed. Delete them yourself when you no longer want them. The copies of contacts that were changed, and the mail server's .NET, go with the uninstall.

---

## Limitations

- **No preview in the pane.** The answer goes straight into your draft, and Ctrl+Z takes it back, all but a new title.
- **The pane only writes.** To search, read or summarize mail that you received, use an AI app with the mail server.
- **No fonts, colors, headings or new tables from Claude in the pane.** Add those in Outlook's editor.
- **One set of prompts and buttons** for all accounts and recipients, and no history of what you typed under **Instruction**.
- **No keyboard shortcuts** of its own.
- **The pane needs the internet.** The mail server finds the mail on this PC without it, but the AI behind your app usually needs it.

---

## Troubleshooting

<details>
<summary><strong>"Publisher cannot be verified" when Outlook starts</strong></summary>

Office asks this the first time Outlook starts with OutlookAI, in a window called **Microsoft Office Customization Installer**. It names OutlookAI, a file in `AppData\Local\OutlookAI\Setup` and "Unknown Publisher". Choose **Install**, and Office does not ask you again.

It asks because OutlookAI is signed with a certificate of its own and not with one that is bought. For the same reason Windows SmartScreen can warn about the installer.

To check it first, compare the thumbprint under **More Details**:

```
2578F7B8 69383572 E751DD6B 61B5374C 55C6E995
```

An update is installed only when it is signed with this same certificate.
</details>

<details>
<summary><strong>OutlookAI is not in Outlook: no button and no pane</strong></summary>

1. Close Outlook and start it again. When the window **Microsoft Office Customization Installer** comes up, choose **Install**.
2. Open File > Options > Add-ins. When OutlookAI is under "Disabled Application Add-ins", choose **Disabled Items** at the bottom, press **Go**, select OutlookAI, press **Enable** and restart Outlook.
3. Run the [installer](../../releases/latest) again. It puts a whole OutlookAI in place, and your settings stay.

An update that was cut off in the seconds in which it copies its files, by a power cut for example, leaves Outlook without OutlookAI. Step 3 repairs that; OutlookAI cannot do it itself, because the part that looks for updates is gone too.
</details>

<details>
<summary><strong>Outlook says that OutlookAI is not trusted</strong></summary>

This is not the question about the publisher, which is expected. Run these in PowerShell and restart Outlook:

```powershell
certutil -f -user -addstore TrustedPublisher "$env:LOCALAPPDATA\OutlookAI\Setup\OutlookAI.cer"
Get-ChildItem -Path "$env:LOCALAPPDATA\OutlookAI\Setup" -Recurse | Unblock-File
```
</details>

<details>
<summary><strong>Windows asks to delete an old certificate</strong></summary>

Answer **Yes**. OutlookAI 1.0.0.1 to 2.3.1.111 was signed with a certificate whose private key has leaked, so setup removes the trust that your PC still has in it. Windows asks about it in a window called **Root Certificate Store**, and its thumbprint begins with `E2050606`. An update that installs itself does not ask, and leaves it for the next time you run the installer.
</details>

<details>
<summary><strong>The pane says that Claude Code was not found, is too old, or is not signed in</strong></summary>

- **"Claude Code was not found"**: install it with the native installer, as [Getting Started](#1-claude-code) says. OutlookAI looks only at `%USERPROFILE%\.local\bin\claude.exe`, so an install through npm or WinGet is not found, also when `claude` works in your terminal.
- **"Your Claude Code does not know ..., which OutlookAI needs"**: it is probably too old. Run `claude update`.
- **"You are not signed in to Claude Code"**: run `claude` and sign in.

Then try again in the pane. Outlook needs no restart.
</details>

<details>
<summary><strong>The pane gets no answer from Claude</strong></summary>

- **"Claude Code gave no sign of life for 15 minutes"**: check your internet connection, and try `claude -p "Hello"` in PowerShell. Your draft stays as you have it.
- **"Rate limit reached"** or **"Claude is currently overloaded"**: wait a moment and try again. The first is the limit of your own Claude subscription.
</details>

<details>
<summary><strong>My AI app has no mail tools</strong></summary>

Open [OutlookAI Settings](#outlookai-settings) and read the line of your app on the **AI apps** tab. It names what is wrong:

- **The switch is off:** switch it on.
- **The .NET 11 runtime is missing:** setup could not download it. OutlookAI tries again at every Outlook start, so restart Outlook with internet and wait a few minutes. Where a download is not possible, because there is no internet or a proxy does not let you through, put Microsoft's `dotnet-runtime-11.0.1-win-x64.zip` beside the installer and run that again, or install the .NET 11 runtime from [dotnet.microsoft.com](https://dotnet.microsoft.com/download/dotnet/11.0) and restart Outlook. `%LOCALAPPDATA%\OutlookAI\dotnet-setup.log` says how the last try went.
- **The app is not on this PC:** install it and restart Outlook.
- **The app's configuration cannot be read:** OutlookAI does not touch such a file. Repair it and press **Apply now**.

Then start a new chat. In a project with a `.mcp.json` of its own, check that you approved the server when Claude Code asked. Just after an update or a restart of Windows the mail server can start too slowly for the app; a second new chat helps then.
</details>

<details>
<summary><strong>Outlook does not open, or an assistant says that Outlook is not responding</strong></summary>

An Outlook without a window can hang, and every start of Outlook is then handed to it, so nothing opens. OutlookAI never ends Outlook itself. Your assistant's message names what hangs and the number (PID) of the process. To end it:

1. Open Task Manager with Ctrl+Shift+Esc and go to **Details**.
2. Select **OUTLOOK.EXE** with that PID and choose **End task**.
3. Start Outlook again.

Text in an open mail that was not saved as a draft is then lost. Mail in the Outbox goes out when Outlook runs again. Outlook can need longer to start, because it checks its data file.

When it happens more often, please report it on this project's GitHub page with `%LOCALAPPDATA%\OutlookAI\outlook-start.log`, which holds no mail.
</details>

<details>
<summary><strong>An update does not come, or shows an error</strong></summary>

- **"close Outlook to install ..." stays there:** close Outlook and leave Windows running for a minute.
- **"restart Outlook to use ..." stays there:** the new version is installed, and the Outlook that is open still has the earlier one. Close Outlook and start it again.
- **A message says that something is in the way:** a program uses OutlookAI's folder, such as an AI app that runs as administrator. Close it and choose **Retry**. Without an answer the message closes after five minutes, and OutlookAI tries again later.
- **"update error" in the pane:** click it to read the error. Most often there is no internet, or a firewall or proxy keeps `api.github.com` away. Many Outlooks behind one internet address can use up what GitHub allows that address in an hour; that passes by itself.
- **Setup says that the disk is full:** it needs 64 MB free.

You can always download the [installer](../../releases/latest) and run it over what you have. Your settings stay.
</details>

<details>
<summary><strong>Showing us what the pane did</strong></summary>

Click the version at the bottom of the pane 7 times within 3 seconds. From then on the pane keeps a log in memory of every action on the mail you are writing, with your whole instruction and the start of your draft, your signature, the quoted mail and Claude's answer. Click "Debug enabled (click to copy)" to copy it. Read it before you send it to anybody, because it holds text of your mail.
</details>

---

## Building from Source

You need Visual Studio 2026 with the workloads for Office/SharePoint development and .NET desktop development, and the .NET 11 SDK. Clone this repository and build the add-in:

```
powershell -ExecutionPolicy Bypass -File Tools\Switch-AddInBuild.ps1 -Commit HEAD -BuildOnly
```

That builds the last commit, with `OutlookAI.Core.AddIn`, which the add-in and the mail server share. It signs the add-in with a key that it makes for that build, and registers nothing. [McpServer/README.md](McpServer/README.md) says how to build, test and register the mail server.

**Which build your Outlook loads.** To try a commit in your own Outlook and to go back:

```
powershell -ExecutionPolicy Bypass -File Tools\Switch-AddInBuild.ps1 -Commit <commit> -Execute
powershell -ExecutionPolicy Bypass -File Tools\Switch-AddInBuild.ps1 -Restore -Execute
powershell -ExecutionPolicy Bypass -File Tools\Switch-AddInBuild.ps1 -Status
```

The first builds that commit, copies it to `%LOCALAPPDATA%\OutlookAI\DevBuilds` and registers the copy, the second puts the installed release back, which has to be installed, and the third says what Outlook loads. Without `-Execute` the first two only say what they would change. It counts from the next start of Outlook.

**In Visual Studio** open `OutlookAI.slnx`. A build there needs the certificate that signs the releases, which only the maintainer has: put the thumbprint of a code-signing certificate of your own in `ManifestCertificateThumbprint` in `OutlookAI.csproj`. It registers itself with your Outlook, which debugging needs, and stays registered afterwards.

**How the pane uses Claude Code.** It starts `claude -p` for each mail at its first request and keeps it for the conversation. Claude Code runs without tools, without MCP servers and without a saved transcript, in an empty folder of its own, `%LOCALAPPDATA%\OutlookAI\claude-work`. `McpServer/OutlookAI.Core.AddIn/ClaudeCommand.cs` has the exact arguments.

**Releases** are built, tested, signed and published from the maintainer's PC by `Tools/Publish-Release.ps1`. There is no CI.

---

## License

OutlookAI is **source-available** under a **variant of the Functional Source License 1.1 (MIT Future License)**. Each version also becomes available under the **MIT License** on the **fifth** anniversary of its release, where the standard licence says the second. Until then you may use, copy, modify and redistribute it for any purpose except a competing commercial product or service. Your own internal use, non-commercial education and research, and professional services for somebody who uses it are expressly allowed.

It is not the standard FSL: do not refer to it or distribute it under the SPDX identifier `FSL-1.1-MIT`. Where an SPDX expression is needed, use `LicenseRef-OutlookAI-FSL-1.1-MIT-5yr`. [LICENSE](LICENSE) has the terms, and they prevail over this summary.

**Every release up to and including v3.1.0.325 was published under the MIT License, and stays under it for whoever has it**, as does the source up to the commit that changed the licence.

OutlookAI began as a fork of [OutlookAI by kirklandsig](https://github.com/kirklandsig/OutlookAI), which is under the [MIT License](https://github.com/kirklandsig/OutlookAI/blob/master/LICENSE).

Setup puts the licence in OutlookAI's folder as `LICENSE.txt`. [THIRD-PARTY-NOTICES.txt](THIRD-PARTY-NOTICES.txt) beside it names every program file there that others made, with its licence, and what else setup brings. The folder `package-notices` has the notices that those packages carry.

## Acknowledgments

- [kirklandsig/OutlookAI](https://github.com/kirklandsig/OutlookAI), the project that this one began from
- [Claude Code](https://code.claude.com/docs/en/overview), the AI behind the pane
