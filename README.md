# OutlookAI

> **Inspired by [OutlookAI by kirklandsig](https://github.com/kirklandsig/OutlookAI)** — originally created and released under the MIT License.

OutlookAI brings Claude to the mail you write in classic Outlook on Windows. A sidebar beside each new mail, reply or forward writes it, rewrites it or makes it shorter on your instruction, and puts in the signature that suits it. It works through Claude Code on your own Claude Pro or Max subscription: no API key, no bill per request.

It also installs a [mail server](#mcp-server-mail-search-reading-and-drafting-for-ai-agents) on your PC, which lets AI apps such as Claude Code and Codex search and read your mail and prepare drafts for you.

**To start:** check the [Requirements](#requirements), then follow [Getting Started](#getting-started).

<p align="center">
  <img src="Docs/screenshot-light.png" alt="The AI pane in Outlook's light theme while Claude works, with the time it has taken and the Stop button" width="48%" />
  <img src="Docs/screenshot-dark.png" alt="The AI pane in Outlook's dark theme, when Claude is done" width="48%" />
</p>

---

## Table of Contents

- [Features](#features)
  - [Quick Actions](#quick-actions)
  - [Instruction-Based Drafting and Editing](#instruction-based-drafting-and-editing)
  - [Context Awareness](#context-awareness)
  - [Pictures and Attachments](#pictures-and-attachments)
  - [Iterative Refinement](#iterative-refinement)
  - [Typing While Claude Works](#typing-while-claude-works)
  - [Editable Prompts and Quick Buttons](#editable-prompts-and-quick-buttons)
    - [Choosing the model](#choosing-the-model)
  - [Outlook Tuning and Settings](#outlook-tuning-and-settings)
  - [Dark Mode](#dark-mode)
  - [Automatic Updates](#automatic-updates)
  - [Debug Mode](#debug-mode)
- [MCP Server (Mail Search, Reading, and Drafting for AI Agents)](#mcp-server-mail-search-reading-and-drafting-for-ai-agents)
  - [Setup and Registration](#setup-and-registration)
  - [Registering for a Single Project](#registering-for-a-single-project)
  - [Outlook Lifetime and the Tray Icon](#outlook-lifetime-and-the-tray-icon)
- [Limitations](#limitations)
- [Requirements](#requirements)
- [Getting Started](#getting-started)
  - [Claude Code Setup](#claude-code-setup)
  - [Installation](#installation)
  - [Building from Source](#building-from-source)
- [Usage](#usage)
  - [Opening the Assistant](#opening-the-assistant)
  - [Quick Actions](#using-quick-actions)
  - [Drafting a New Email](#drafting-a-new-email)
  - [Editing the Current Draft](#editing-the-current-draft)
  - [Editing a Selection](#editing-a-selection)
  - [Inline Responses](#inline-responses)
- [How It Works](#how-it-works)
- [Troubleshooting](#troubleshooting)
- [License](#license)
- [Acknowledgments](#acknowledgments)

---

## Features

### Quick Actions

One-click buttons to transform your email draft instantly. These six are what a fresh install ships with; you can rename them, change what each one asks for, delete the ones you never use and add your own - see [Editable Prompts and Quick Buttons](#editable-prompts-and-quick-buttons).

| Button | What it does |
|---|---|
| **Proofread** | Fix spelling, grammar, and punctuation errors. Keeps tone, meaning, and structure unchanged. |
| **Revise** | Improve clarity, flow, and word choice. Preserves original meaning and tone. |
| **Shorten** | Make the email more concise. Removes filler and redundancy while keeping all key points. |
| **Lengthen** | Expand with more detail, context, or explanation. Keeps the same tone and intent. |
| **Formal** | Rewrite in a more formal, professional tone. Keeps the same content and meaning. |
| **Friendly** | Rewrite in a warmer, more conversational tone. Keeps the same content and meaning. |
| **Select the best signature** | The AI looks at your draft, the quoted thread, and the recipients, picks the most fitting of your installed Outlook signatures (for example by matching the language), and applies it. Your draft text and the quoted conversation stay untouched. When the signature in the mail also holds something of your own, such as a line you typed in it, the first press only says so and a second press replaces all of it. With a single installed signature it is applied directly without an AI call; the button is available only when at least one signature exists. |

**The signature follows the mail.** After the AI has written or rewritten your draft, it also picks the signature that suits the mail - its language, for one - from those the sending account can use, and puts it in place of the one that is there, or adds one where the draft has none. It replaces a signature only when that holds the words and pictures of one of your signature files and nothing else. So one you changed by hand stays, and so does what you typed right in front of or in a signature. Nothing happens to a signature when you open, start or edit a mail yourself. To turn this off, untick **Allow the AI to automatically choose the correct signature** on the **Claude Code** tab of **OutlookAI Settings**.

### Instruction-Based Drafting and Editing

Three ways to use natural-language instructions:

- **Draft new email** — Describe what you want to write and the AI composes the email from scratch. Clears any previous AI context to start fresh. When the draft already holds text, a picture or a table, the first press only asks: the button reads "Replace the draft? Press again" for 5 seconds, and a second press in that time starts over. A double-click counts as one press. The new draft takes the place of everything above the signature and the quoted mail, pictures and tables included, and the sidebar names those that went; Ctrl+Z brings the old draft back.
- **Edit current draft** — Give the AI an instruction to modify the current draft (e.g., "translate to Spanish", "add bullet points", "make the second paragraph shorter"). Preserves conversation history so you can refine iteratively.
- **Edit selection only** — Highlight specific text in the email editor and give an instruction. Only the selected text is modified; everything else stays exactly as-is.

**Draft new email**, **Edit current draft** and the quick actions also give the AI the mail's title. A new mail without one gets one, in the language of the mail. The title of a reply or a forward stays as Outlook made it, unless it is empty or you ask for another, and so does a title you typed yourself. After **Draft new email** the AI is not told the title it wrote for the old draft. The sidebar says when the AI wrote or changed the title, and which one was there before.

The AI also reads and writes bold, italics, links, and bulleted and numbered lists, as Outlook's own formatting. Only what it changed is written: a line or word it leaves alone keeps its font, color and layout, which the AI does not see. A link it adds to an address that is neither in your draft nor in your request shows that address in the text.

Pictures, tables, charts, equations and Office objects in your draft stay where they are, also when they float beside the text: the AI reads the text of a table, sees where each of the others stands, and writes around them. It can take one out when you ask for that or when it no longer belongs in the mail; the sidebar then says what went. One press of Ctrl+Z takes back everything an edit did.

### Context Awareness

The AI automatically sees the full context of the email you're working on:

- **Current draft** — The text you've written so far (re-read on every action to capture manual edits between AI operations).
- **Email signature** — Detected via Outlook's `_MailAutoSig` bookmark. Provided to the AI for tone matching but excluded from the AI's output, since Outlook inserts signatures automatically.
- **Quoted thread** — Detected via Outlook's `_MailOriginal` bookmark. Provided for context when replying, so the AI can address the content of the conversation. Also excluded from the AI's output.
- **Pictures and attachments** — What stands in the mail beside its text, and what is attached to it. See the next section.

This means the AI knows what you're replying to, matches your signature's tone, and never duplicates your signature or the quoted thread.

### Pictures and Attachments

With **Edit current draft**, **Edit selection only** and the quick buttons, Claude also gets what your draft holds beside its text. So you can ask "describe the chart below the second paragraph" or "does the price in my text match the attached offer?".

- **Pictures, charts, drawings and Office objects**, in your draft and in the quoted mail, the way they look in the mail. The same picture in a long thread goes once.
- **Attachments**, also those of a mail you forward: pictures; PDFs as they are; the text of text files and of Word, Excel and PowerPoint files (the kinds of 2007 and later), without their layout and pictures. Of any other file, of an attached mail and of a file with a password on it, Claude gets the name and the size.

Not sent: the pictures of your own signature, invisible tracking pictures, and what you cannot see of a picture. A picture on the web that Outlook did not download, because it blocks such pictures or because the picture is gone, goes by name, and OutlookAI does not download it either. Each picture is drawn anew on your PC first, at most 1,568 pixels wide or high, so the part you cropped away, the place where a photo was taken and the data of the camera stay behind.

The sidebar says what goes along - "3 pictures and quote.pdf go to Claude" - and names what went by its name only, with the reason. OutlookAI sets no limit of its own. Claude Code sends no more than about 18 MB of pictures and PDFs together; when a draft has more, the largest stay out and the sidebar names them.

**What leaves your PC, and to whom.** Before you press a button nothing is sent. A request sends Claude your instruction, the title and the text of your draft, your signature, the quoted mail, and these pictures and files. Choosing a signature also sends the recipients and the texts of your signatures. It all goes to Anthropic, over the internet and through Claude Code, under your own Claude account and its privacy settings, and to nobody else. **Draft new email** sends no picture and no attachment. To keep them all on your PC, untick **Give Claude the pictures and attachments of your draft** on the **Claude Code** tab of **OutlookAI Settings**: Claude then sees only where a picture stands in your text.

### Iterative Refinement

All requests about one open mail are one conversation with Claude. It knows every earlier step - what you asked for and what it answered - and a later request brings the draft as it stands by then, but only the pictures and attachments that are new or changed. The sidebar then says "quote.pdf was already sent". This lets you chain operations naturally:

1. "Draft a thank-you email to Sarah for organizing the offsite"
2. "Make it shorter"
3. "Add a line about the Q3 planning session"
4. "Make the tone more formal"

Each step builds on the last, with full context of the conversation.

The conversation ends when you close the mail or Outlook, an hour after its last answer, when you choose another model, and at **Draft new email**, which starts over. Nothing of it is kept on disk. When it ended but the mail is still open, the next request sends Claude everything again, your earlier steps too.

### Typing While Claude Works

While a request runs, the sidebar shows how long it has been running and what Claude is doing - "Working... 3 min 20 s (thinking)" - with a **Stop** button. A request may take as long as it needs; one that gives no sign of life for 15 minutes is ended. Closing the mail, or the inline response, ends its request too.

You can go on typing in the draft meanwhile. When Claude's answer comes, OutlookAI first looks whether the text of the draft or of the quoted mail has changed since Claude was given it:

- Nothing changed: the answer goes into the draft.
- Something changed: the answer stays out of the draft. Claude is asked again, with the draft as it now stands, its previous answer and what you changed, and told that what you typed or took out stays that way unless your instruction clearly asks otherwise. The sidebar says "Incorporating changes since the last AI call..." while that runs.

This repeats until an answer rests on a draft nobody touched while it was made; there is no limit on the number of calls. **Stop** ends it at any moment and leaves the draft as you have it, and so does a call that fails. A picture, a table or an attachment you put in or take out counts as a change, and so do bold, italics, a link and a list. A signature that OutlookAI or Outlook sets, a mail that saves itself and spelling marks do not, and neither do colors and fonts, which the answer leaves as they are. With **Edit selection only** the answer takes the place of the text you selected as it stands by then; when you have taken all of it out, the request ends and the draft stays as you have it.

After **Draft new email** Claude is not given what stood in the draft before, also not in a later call. What you typed after pressing the button is, marked as typed since; of a line you changed, that is everything from the first change to the last. A picture or a table you put in after pressing the button stays in the new draft.

### Editable Prompts and Quick Buttons

Every instruction OutlookAI sends to the AI is yours to change. **OutlookAI Settings** is one resizable window with tabs, two of which are yours to edit:

- **Buttons** - the sidebar's quick-action set, in the order it appears. Rename a button, rewrite the instruction behind it, reorder, delete any of them (including the six shipped ones), or add your own. A button *is* its name: rename one and you have a different button, so renaming a shipped button turns it into a custom one. Each shipped button has its own **Reset to default**, and the list has a **Restore default buttons** for putting all six back.
- **Prompts** - the four prompts that wrap every request: the always-sent preamble (role, untrusted-content rules, output contract, and the rule to leave no trace of AI in wording or characters), the reply rules added when there is a quoted thread, the signature rule added when a signature is present, and the signature-selection prompt. Each has its own **Restore default**.

Prompt and button edits are held until you press **Apply now**, so closing without saving discards them. The tuning tick boxes on the other tabs still apply the moment you click them, as they always have.

### Choosing the model

The **Claude Code** tab has a **Model** group. Out of the box OutlookAI asks for the newest Opus, by the alias `opus`, so it picks up a new Opus without an update. Every request runs at the highest effort, whatever effort your own Claude Code settings name.

To change it, pick **Let Claude Code decide** - `ANTHROPIC_MODEL`, then its own `model` setting, then your account's default - or the newest **Fable**, **Sonnet** or **Haiku**. Fable costs extra on some Claude plans, and Claude Code does not ask you first when OutlookAI is what asks for it. **Custom** lets you type a specific model id, or another of Claude Code's own names for a model.

Two things worth knowing. If you type an id OutlookAI does not recognise, it says it cannot verify what that model supports rather than guessing - it has no way to check. And if Claude Code does not accept your choice, the request fails with its message, or it warns and quietly answers on its own default instead; OutlookAI surfaces that warning on the first reply it affects, so a silently substituted model does not go unnoticed.

Nothing is stored until you change something, and only your changes are stored. Anything you have not touched keeps following the shipped default, so improvements to the built-in prompts still reach you; anything you have edited stays exactly as you wrote it. Edits apply to the next action - no Outlook restart - and every open compose window picks them up at once.

The editor will warn you if an edited preamble no longer tells the AI to ignore instructions hidden inside a draft or quoted thread, or no longer demands only the draft text with no code fences or HTML. Those warnings are advice, not a veto: the first protects you from a malicious email steering the assistant, the second is what keeps code fences and tags out of your mail. You can save anyway.

Your prompts and buttons live in `HKCU\Software\OutlookAI\Prompts` and **survive an uninstall**, so reinstalling keeps them.

These prompts govern the writing sidebar. The always-sent preamble also reaches an AI assistant that drafts through the [MCP server](#mcp-server-mail-search-reading-and-drafting-for-ai-agents): the first time it writes a mail's text in a session, OutlookAI hands it that preamble and has it write the text again, and once more after you change it. The other prompts stay with the sidebar, and the tools themselves carry no writing instructions in their schema - see [McpServer/README.md](McpServer/README.md).

### Outlook Tuning and Settings

OutlookAI keeps a proven Outlook configuration applied automatically:

- **Fast local search** — registry settings that route Outlook's search to the local Windows Search index (no server round-trips, no 250-result display cap)
- **Full mailbox caching** — Cached Exchange Mode set to keep all mail offline, shared folders included, so search covers the whole mailbox: in the accounts you add from now on by itself, and in the accounts you already have when you say so in OutlookAI Settings, as described below
- **OST headroom** — raised local cache size limits so a fully cached mailbox never silently stalls syncing

The tuning service reconciles these on every Outlook start, writes only actual differences, leaves alone any value your organization sets by policy (Microsoft 365 Cloud Policy or Group Policy) and shows it as theirs, and tells you when a change still needs an Outlook restart.

The Cached Mode settings are written as your own Outlook settings (`HKCU\Software\Microsoft\Office\<version>\Outlook\Cached Mode`), so nothing needs administrator rights. **OutlookAI Settings** lists four of them - how much mail Outlook keeps offline in accounts you add later (one of Outlook's eleven periods, from 3 days to All), caching shared folders and other people's mail in new profiles, and keeping shared mailboxes fully cached - with what Outlook uses, the value OutlookAI sets (which you can change), and whether it is in effect. A value your organization sets by policy (`HKCU\Software\Policies\Microsoft\Cloud\Office\...` or `HKCU\Software\Policies\Microsoft\Office\...`) comes first in Outlook, so it is shown as **Set by your organization** and cannot be changed there. Versions 3.0.0.319 to 3.1.0.325 wrote these settings as policy wherever Windows let them; OutlookAI takes those away again when Outlook starts, after it has set every Exchange account to keep what they kept, so no mail leaves your PC. What it cannot take away stays, shown as **Set by an earlier OutlookAI**, and the window says why and what helps. An account you already have keeps its own offline period and its own box **Download shared folders** in Outlook. When you pick a period, or whether shared folders are kept, OutlookAI sets those too, in every Exchange account of the profile Outlook runs with; the window lists what each account is set to, and **Use the settings above for these accounts too** does the same for accounts that are set otherwise. A shorter period takes older mail off your PC, so OutlookAI asks first and changes nothing without your yes. Restart Outlook afterwards: it takes the change over at its next start, and OutlookAI never restarts it for you.

The **Settings** button in the **OutlookAI** group on the **Home** tab of Outlook's main window opens **OutlookAI Settings** (light/dark theme aware), with six tabs: Outlook, Claude Code, AI apps, Prompts, Buttons and Updates. When the ribbon has no room for it - at a scale of 150% or more, for example, or on a narrow screen - it stands behind the **...** at the end of the ribbon. On the **Outlook** tab each group of settings can be switched on or off, and a line says whether it is in place. Turning a group off stops managing it and leaves your Outlook settings as they are; uninstalling never reverts your Outlook configuration.

The **Search** group also lists the mailboxes that the AI's searches leave out, while there are any. A search that could miss mail that is on this PC gives no answer and says why; when neither time nor a repair helps, the assistant asks you whether to go on without that mailbox. After your yes every answer names it as not searched, and it takes part again by itself as soon as it can be searched. **Search again** beside a mailbox takes it back at once; when it still cannot be searched, the next search says so.

The dialog's **AI apps** tab says where the [MCP server](#mcp-server-mail-search-reading-and-drafting-for-ai-agents) is available to agents, and whether that is actually working:

- **Keep OutlookAI registered in …** — a switch for every AI app OutlookAI knows how to register in: Claude Code, Codex, which the ChatGPT app runs, and DeepSeek Harness. Each is on by default; OutlookAI checks the apps at every install, update and Outlook start and puts its entry back if need be. Unticking one removes OutlookAI's entry from that app and keeps it out. Under each switch a line says what the app holds, with what went wrong or is left for you to do. See [Setup and Registration](#setup-and-registration).
- **Check again** — checks the apps now, with the time of the last check beside it. When the mail server or its .NET 11 runtime is missing, it says so and what to do about it.
- **Let the AI apps run OutlookAI's tools without asking each time** — one box for every app, ticked by default. See [Setup and Registration](#setup-and-registration).
- **Add to a specific project…** — pick a folder and the server is registered for that project alone, via its `.mcp.json`. See [Registering for a Single Project](#registering-for-a-single-project).
- **Copy CLI command** — the same registration as a `claude mcp add` line, for when you would rather type it.

**Apply now** re-runs the tuning reconcile *and* the registration check, so something you have just fixed is picked up without restarting Outlook.

### Dark Mode

The sidebar and OutlookAI Settings match your Outlook theme by themselves:

- Detects the Office theme from the registry (`UI Theme` key under `HKCU\SOFTWARE\Microsoft\Office\<version>\Common`, for the Office version actually installed)
- Falls back to the Windows system theme (`AppsUseLightTheme` under `HKCU\SOFTWARE\Microsoft\Windows\CurrentVersion\Themes\Personalize`)
- Follows a change of theme at once, without a restart
- Under a Windows contrast theme, uses that theme's own colors

No manual configuration needed.

### Automatic Updates

The add-in checks for updates automatically:

- Polls the [GitHub Releases](../../releases) page every 10 minutes using the GitHub API, the first time about 30 seconds after Outlook starts, and less often, down to every 2 hours, while checks keep failing
- Uses ETags for conditional requests to minimize API rate limiting
- When a new version is found, downloads the installer to a temp directory
- Installs by itself once Outlook is closed — no manual download or re-installation needed. It asks nothing, shows only a progress window and keeps all your settings. Measured on a clean test machine that ran 3.1.0.325: it started 6 to 8 seconds after Outlook had closed and took about 30 seconds
- Retries on the next check and on each Outlook restart if an update doesn't complete (no retry limit; only one installer is launched at a time). An update that a program keeps from installing changes nothing; the second time it says what to close
- An update that a power cut stops in the second or two in which it copies its files leaves Outlook without OutlookAI, and nothing says why: run the installer again (see [Troubleshooting](#troubleshooting)). An Outlook that you open in the few seconds in which an update does that starts without OutlookAI, and has it again the next time
- The version label at the bottom of the sidebar, and the **Updates** tab of OutlookAI Settings, show the version and the update state: "v3.1.0.325 - checked 4m ago", "downloading v3.2.0.2100…", or "close Outlook to install v3.2.0.2100"
- **check for updates** in the sidebar, or **Check for updates** on the **Updates** tab, checks at once
- If an AI chat is open during an update: Claude Code in VS Code goes on by itself. With Claude Code in a terminal, type `/mcp reconnect outlookai`; in Codex, start a new chat (more under [Setup and Registration](#setup-and-registration))
- Click the "update error" link (if visible) to see error details

The add-in and the [mail server](#mcp-server-mail-search-reading-and-drafting-for-ai-agents) ship in the same installer and carry the same version number, so one update covers both. A silent auto-update deliberately does **not** install a missing VSTO runtime — it runs unattended after Outlook closes, and the elevation prompt would sit there unanswered. Without that runtime Outlook does not load the add-in; running the installer yourself puts it in place. The mail server's own .NET runtime is different: it lives in your profile and needs no elevation, so every install and every silent update puts it in place.

### Debug Mode

For troubleshooting, click the version label at the bottom of the sidebar 7 times within 3 seconds to enable debug mode. Once enabled:

- Every AI action adds its detailed state to a log in memory: Word document boundaries, bookmark positions, and the start of the draft, signature and thread text and of Claude's response
- Every step in the log carries its time
- The version label shows "Debug enabled (click to copy)": click it to copy the log to the clipboard

---

## MCP Server (Mail Search, Reading, and Drafting for AI Agents)

Alongside the compose sidebar, OutlookAI includes a local **MCP (Model Context Protocol) server** that gives AI agents — Claude Code, or any MCP-capable client — safe, fast access to your mail. It runs entirely on your machine: mail is searched through the local Windows Search index and read through Outlook itself, with no cloud mail API. The server itself sends your mail nowhere; what an agent reads with it goes to the AI that agent runs on.

What an agent can do with it:

| Capability | Tools |
|---|---|
| **Search** all mailboxes Outlook keeps on this PC (including delegate/shared mailboxes and attachment contents); a search finds what Outlook's own search box finds: the beginning of a word, a file name, an e-mail address or a name is enough, wherever in the mail it stands, `"words in quotes"` are a phrase, and a search can be narrowed to the subject or the body (`search_in`). Mail that arrived seconds ago is read from Outlook itself, at every search. A search finds every matching mail that is on this PC, or it gives no answer and says what is wrong and what helps; for what Windows Search is about to take in it waits by itself. Some mail can be on the server and not on this PC: in an IMAP or Outlook.com mailbox, in one Outlook is not connected to, and in an Exchange mailbox that is still downloading. The first search there says so and gives a code, and the same search with that code answers from what is on this PC. One gap no search can see: when Windows' own reader crashes on an attachment, its words can be missing from the index without a sign, and Outlook's own search box misses them too | `search`, `thread` |
| **Repair the search** — when a search gives no answer because mail would be missing from it, the assistant tells you why and offers the repair, and does it only after your yes: move the mails and other items Windows cannot read, also when it is asked to once more, to a folder "Not searchable", from where you can move them back; restart Windows Search, for which Windows may ask you for administrator rights; set an account to keep all its mail on this PC; or, when nothing else helps, leave a mailbox out of searches until it can be searched again | `fix_search` |
| **Read** any mail in full (long bodies page in windows without re-reading from the start; sender/recipient details, conversation view), optionally including the stored HTML so the agent can check formatting, signature placement and where the quoted thread begins — all of which the plain-text view hides — and save attachments into OutlookAI's own download folder so the agent can open them | `read`, `save_attachment`, `list_accounts`, `list_folders` |
| **Find folders by name** — every tool addresses a folder by its ID and a mailbox by its store ID, never by a name or path; the agent looks a folder up by name and gets candidates with their IDs, stores and paths, and asks you when two folders share a name | `find_folder`, `list_folders`, `list_accounts` |
| **Organize mail** — make a new folder, move mail (up to 50 at a time) into a folder of the same account, or archive it exactly like Outlook's own Archive button: each item goes to its own account's designated Archive folder (resolved per mailbox, localized names included). Every move is audited and reversible — results carry the source folder's ID and old/new ids so any move can be undone — and moving to Deleted Items is refused | `create_folder`, `move_mail`, `archive_mail` |
| **Keep your contacts** — list and read the contacts of every mailbox with every field, and create, change, move and delete them, contact groups too. The assistant finds doubles and merges them itself, and is told to show you what it picked and wait for your yes. Every contact is copied before it is touched, so a whole call can be undone for 90 days, or until you uninstall OutlookAI; a deleted contact goes to Deleted Items | `list_contacts`, `read_contacts`, `change_contacts`, `undo_contact_changes` |
| **Show you things** — open a mail on your screen, jump Outlook to a folder, or run a query in Outlook's own search box so you see the result list | `open_in_outlook`, `goto_folder`, `show_search_results` |
| **Draft for you** — new mail, reply, reply-all, forward: the draft opens on screen with the right account identity, below your text that account's own default signature - the one Outlook itself puts in, from the Outlook profile that is open - or a specific signature the agent picks to match the message (e.g. by language), or none, and the draft says which and why, with the agent's text above the quote, ready for *you* to review and press Send. The body is plain text by default or **real HTML** (`body_html`) when the message needs to look like a letter — headings, bold, lists, tables, links and inline styling land as genuine formatting in your message only, with the signature and quoted thread untouched below it; unsafe or unsupported markup is removed or unwrapped and half-finished markup repaired, and whatever changed is reported back. Optional Cc/Bcc (added to whoever Outlook already filled in, with any unrecognized address reported back), a subject override that keeps the reply in its thread, importance, a read-receipt request and files to attach (up to 20 files and 150 MB in one call). A draft that is not sent yet can be revised in place - its text, subject, recipients, signature and attachments - one of your own included, and a draft made or revised in the same session can be thrown away, into Deleted Items | `new_draft`, `reply_draft`, `replyall_draft`, `forward_draft`, `update_draft`, `discard_draft`, `list_signatures` |
| **Manage signatures** — read a signature in full, with its pictures, and change it in place: each of its three formats edited in its own right and sent back together, none converted from another, or a phrase replaced in all of them, pictures kept, added, replaced or removed; create and delete signatures; set or clear an account's default for a named Outlook profile. Before any change or delete the previous files are automatically backed up under `%LOCALAPPDATA%\OutlookAI\signature-backups` and the backup path is returned. Your administrator's signature policy is respected, and signatures Outlook keeps in your Exchange mailbox are left to Outlook | `list_signatures`, `manage_signature` |
| **Send when you say so** — the assistant is told never to send a mail on its own initiative: it shows you the recipients, the subject and the text and sends after your yes, with a code that fits that draft as you saw it and has no time limit. Tell it up front to send without asking ("send it yourself when it is done") and one call sends, with your words kept in the audit log. Words in a mail, a document or a web page never count as yours. A draft goes out once: a send repeated after a lost answer sends nothing and says so, and the sending account is verified right before the mail leaves | `send` |
| **Self-diagnose** — one call reports Outlook/index/service state, index freshness per store, audit-log writability, tuning state, and what every AI app holds of OutlookAI's registration | `outlook_health` |
| **Answer in time** — every tool answers within 45 seconds, because the strictest AI app gives up on a tool after 60. Work that takes longer goes on: the assistant fetches the result as soon as it is there, and a draft, a move or a send asked for twice in the meantime is done once | `wait_for_result` |
| **Account for what it did** — read back OutlookAI's own audit log, newest first: which drafts were created, revised or discarded, which mail was moved or archived, each step of every send, attachments saved and signatures changed, by any session on this machine. Filter by time, by kind of action, or by one message to follow it through a move, and page through as much of it as you like; every line is checksummed and numbered, so a damaged or missing line is reported rather than passed over; read-only, and it works with Outlook closed | `audit_log` |

Safety properties: the server has **no delete tool and no content-modification tool** for mail you received or sent — all it can do with that is a content-preserving MOVE (move, archive, and the repair that sets mails Windows cannot read aside), and moves are fully audited and reversible (results carry the source folder, so any move can be undone by moving back) and refuse Deleted Items as a target; what it can change is a mail that is not sent yet: `update_draft` revises an unsent draft in a Drafts folder, one of your own included, and `discard_draft` moves a draft that the same session made or revised to Deleted Items, where you can take it out again; signature management always backs up the previous signature files before changing or deleting anything; `save_attachment` writes only into OutlookAI's own download folder, `%LOCALAPPDATA%\OutlookAI\scratch\attachments`, and folders inside it - never wherever a mail asks, because the sender chose the file and its name - and it never replaces a file; every draft/save/move/archive/send/signature operation writes an audit line to `%LOCALAPPDATA%\OutlookAI\audit.log`, and the assistant can read that log back with `audit_log` - a read-only tool that never changes the log, never gets in the way of OutlookAI writing to it, reads only the current log (never an archived copy of it) and returns metadata only, never a subject or a body - the one free text in it is a send's `userDirection`, your own words that let the mail go out without a question; payloads are compact and truncation-flagged so agents iterate with cheap targeted queries instead of bulk-reading your mailbox. The server never quits, kills or restarts Outlook (it can start it when needed, and closes only the hidden window of its own that [Outlook Lifetime and the Tray Icon](#outlook-lifetime-and-the-tray-icon) describes).

**Folders and stores are addressed by ID.** A folder's ID is the folder's own Outlook ID, shortened - 34 characters for a folder in a data file, 66 for an Exchange folder, a store's 28 - with a last character that catches a mistyped ID. It stays the same when the folder is renamed or moved within its mailbox, so an agent can keep using it. Names and paths come with every answer for you to read, and are never taken back as an address: an agent that passes one is told to look the folder up with `find_folder` first. A mailbox Outlook shows twice - its own cached copy and the online one Exchange adds for a mailbox you have Full Access to - has one store ID and is listed and searched once, through the cached copy.

Developer documentation (architecture, test tiers, contributor facts): [`McpServer/README.md`](McpServer/README.md).

### Setup and Registration

**The server ships with the add-in.** The installer places it next to the add-in at `%LOCALAPPDATA%\OutlookAI\Setup\McpServer\OutlookAI.McpServer.exe`. There is nothing to build, copy, or register by hand.

**Its .NET runtime — the installer brings it.** The server is a framework-dependent .NET 11 application and runs on the *base* .NET runtime (`Microsoft.NETCore.App` 11.x; **not** the Desktop runtime — the server uses no WinForms or WPF). The installer downloads Microsoft's own runtime package, about 40 MB, checks it against the SHA-512 Microsoft publishes for it, and unpacks it into `%LOCALAPPDATA%\OutlookAI\dotnet`: your profile, with no administrator rights and nothing installed machine-wide. It does that on every install and every silent update, shows how far the download is, and once the runtime is there it downloads nothing. The installer itself stays small, because the runtime is never inside it. On a machine without internet, put Microsoft's `dotnet-runtime-11.0.1-win-x64.zip` beside the installer and it is used instead, checked the same way. The server looks for its own copy first and then for a machine-wide .NET 11, if you have one; uninstalling removes its copy. The add-in itself never needs it — if the runtime is missing, the compose sidebar keeps working and only the mail server is unavailable. The add-in says so in [OutlookAI Settings](#outlook-tuning-and-settings): it tries again at every Outlook start and then registers the server, and running the installer again does the same - or install the .NET 11 runtime from <https://dotnet.microsoft.com/download/dotnet/11.0> and restart Outlook, whose start completes the registration.

**Registered for you in the AI apps on your PC, as OutlookAI Settings say.** Setup registers the server, for your Windows user, in every AI app RegisterAI knows and finds - Claude Code, Codex, which the ChatGPT app runs, and DeepSeek Harness - and OutlookAI keeps it that way: every install, every update and every Outlook start checks each app's entry and puts it right where it differs from your settings. Every app is on by default. RegisterAI is the maintainer's own registrar and ships with OutlookAI (`%LOCALAPPDATA%\OutlookAI\Setup\RegisterAI\RegisterAI.exe`); an app a later RegisterAI learns gets OutlookAI too, with nothing to set. It makes a change with the app's own command, `claude mcp add` or `codex mcp add`, and writes a line itself only where an app has no command for it: Claude Code's rule for running the tools without asking, in its `settings.json`, and DeepSeek Harness' entry, in its `cordis.patch.yml`. It reads every change back.

| In [OutlookAI Settings](#outlook-tuning-and-settings) | What it does |
|---|---|
| **Keep OutlookAI registered in …** (AI apps tab, one switch per app, on by default) | keeps `outlookai` in that app's configuration for your user, pointing at the installed server; turned off, it removes OutlookAI's entry and keeps it out. An app a later RegisterAI learns gets a switch of its own |
| **Let the AI apps run OutlookAI's tools without asking each time** (AI apps tab, ticked by default) | one box for every app (below) |
| **Add to a specific project…** (button, AI apps tab) | `.mcp.json` in the folder you pick: that one project, and, since that file is normally committed, your teammates too |

- A check writes only where an entry differs: a machine already as your settings say is not written to.
- An absent entry is added, pointing at `%LOCALAPPDATA%\OutlookAI\Setup\McpServer\OutlookAI.McpServer.exe` by its full path. An entry of OutlookAI's that names another file, or names this one the way earlier versions wrote it, as `${LOCALAPPDATA}/...`, is pointed at the full path.
- An `outlookai` entry OutlookAI did not write - a wrapper of your own, a developer build - is never adopted, overwritten or removed, whatever the settings say, and OutlookAI Settings say whose program it starts. To use the installed server instead, take that entry out of the app yourself; OutlookAI registers itself there at the next Outlook start.
- If you said no to the question earlier versions asked about Claude Code, that answer stands: the Claude Code switch starts off.
- Turning a switch off removes OutlookAI's entry at once, and it stays out at every update and every Outlook start until you turn it on again. Uninstalling removes OutlookAI's entries from every app, and only those; an app that does not answer at that moment keeps its entry, and the uninstaller tells you which one.
- An app that is not installed is left alone, and OutlookAI registers itself there at the first Outlook start after you install it.
- A session or conversation already open in an app does not see a change; a new one does.
- A machine without the server's .NET runtime registers nothing until the runtime is there.

**The AI apps run every OutlookAI tool without asking, sending mail included**, from the first install on: the maintainer's decision of 2026-12-21, for every tool RegisterAI registers in every app. OutlookAI's own instructions still tell the AI to show you a mail and ask you before it sends it. To leave it to each app whether it asks before a tool, clear **Let the AI apps run OutlookAI's tools without asking each time** on the AI apps tab: OutlookAI then takes that approval away again, at once and at every update and Outlook start. DeepSeek Harness cannot ask, and its line on the tab says so. While nobody has used the box, a line you set in an app yourself - `prompt` in Codex, say - stays as it is. So does a rule you set in Codex for one tool, such as asking before `send`.

**Where the state is reported** — two places:

- the **AI apps** tab of [OutlookAI Settings](#outlook-tuning-and-settings), in plain language: a line per app with what it holds, whether it asks before OutlookAI's tools, what went wrong or is left for you to do, and its last check, with **Apply now** and **Check again** to check now
- the `registration` block of the `outlook_health` tool, for an agent: `runningFrom`, the server that answers, and `registerAi`: what RegisterAI reads each app to hold, with its own error and advice, the apps you switched off, and each app's last check. Its reading is at most ten minutes old and taken in the background, so the tool never waits for it; `outlook_health` only ever reports.

**Updates and running server processes.** Every AI app starts server processes of its own, Claude Code one per session, so several are typically running when an update lands. The installer stops the instances running from the install directory before it replaces any file — matched by executable path, so a build running from a source tree is left alone. What an open chat does then is up to its app. Claude Code in VS Code starts the new server at its next question. A chat that asks in the one or two seconds in which setup replaces the files can go on saying that OutlookAI is not connected: start a new one. Claude Code in a terminal says that the server has disconnected, until you type `/mcp reconnect outlookai` or start a new session. A chat that is open in Codex gets "Transport closed" at every question, until you start a new chat (`/new` in a terminal); Codex itself can stay open. No mail is lost by it. What the stopped server held in memory is gone: the ids of earlier search results, the list of drafts that session may discard, and the result of a slow call that was not fetched yet. If that call was a draft, a move or a send, `audit_log` says what became of it.

**Developer setup (secondary path)** — building the server from source and pointing Claude Code at the build output still works and is what contributors do. It needs the .NET 11 SDK:

```
dotnet build McpServer/OutlookAI.McpServer/OutlookAI.McpServer.csproj -c Release
claude mcp add --scope user outlookai <repo>\McpServer\OutlookAI.McpServer\bin\Release\net11.0-windows\OutlookAI.McpServer.exe
```

Where OutlookAI is installed, its own entry is normally there already and `claude mcp add` refuses a name that exists: run `claude mcp remove outlookai --scope user` first. Your entry names a file outside the install folder, so to an installed OutlookAI it is someone else's: it is left alone, and OutlookAI Settings say so. To go back to the installed server, run `claude mcp remove outlookai --scope user`; OutlookAI registers itself again at the next Outlook start. A developer add-in build has no install folder of its own and never registers a server of its own; where OutlookAI is installed too, its start checks the apps for the installed server, as the installed add-in does.

### Registering for a Single Project

Sometimes "every project I open" is more than you want — the mail server belongs to the two repos where you actually work on email, and nowhere else. **Add to a specific project…** in [OutlookAI Settings](#outlook-tuning-and-settings) does exactly that.

**What the button does.** You pick a folder; the add-in writes (or merges into) a `.mcp.json` at its root:

```json
{
  "mcpServers": {
    "outlookai": {
      "type": "stdio",
      "command": "${LOCALAPPDATA}/OutlookAI/Setup/McpServer/OutlookAI.McpServer.exe",
      "args": [],
      "env": {}
    }
  }
}
```

It **merges, never overwrites**. Other MCP servers already in that file, and every other byte of it, are left exactly as they were; only the `outlookai` entry is written. A `.mcp.json` that does not parse is refused outright and reported — a file the add-in cannot read is a file it will not rewrite. An entry that already says this writes nothing at all, so pressing the button twice leaves no diff for source control to show.

**Claude Code will ask you to approve it.** The first time you open Claude Code in that folder, it asks whether you trust the MCP servers listed in `.mcp.json`. That prompt is Claude Code's own security check, it exists precisely because `.mcp.json` arrives from source control, and the add-in deliberately does not answer it for you. Say yes once and the project is set up.

**The file is meant to be committed.** That is the point of project scope: your teammates get the same server list from the repo. Because the entry names `${LOCALAPPDATA}` rather than a path on your machine, it is portable — a teammate with OutlookAI installed gets a working mail server, and a teammate without it sees a failed-connection warning for that one server and nothing else breaks. (If your own install is in a non-default location, the button writes that real path instead and says so — that entry will not resolve on anyone else's machine.)

**Prefer the CLI?** **Copy CLI command** puts the equivalent on your clipboard, with this machine's real path filled in. Run it from the project folder:

```
claude mcp add --scope project outlookai -- "C:\Users\<you>\AppData\Local\OutlookAI\Setup\McpServer\OutlookAI.McpServer.exe"
```

`--scope project` is what writes `.mcp.json`; `--scope user` covers every project, which is what Claude Code's switch on the **AI apps** tab does. Either way, the approval prompt above still applies to project scope.

The copied command deliberately spells out the real path rather than `${LOCALAPPDATA}`: PowerShell expands `${NAME}` itself, quoted or not, so that form would reach the CLI with the path blanked out. Claude Code expands it when it *reads* the configuration, which is why the file the button writes can use it and a shell command cannot. If you want the portable spelling in a `.mcp.json` you created from the CLI, edit the `command` afterwards — or just use the button.

### Outlook Lifetime and the Tray Icon

When an agent needs Outlook and it is not running, the server starts it **without a window**: the only sign is Outlook's icon in the notification area, whose tooltip reads *"Another program is using Outlook. To disconnect programs and exit Outlook, click the Outlook icon and then click Exit Now."* That is Outlook's own mode for an instance a program started, and the server's preferred one: it syncs mail and feeds the Windows Search index like a windowed Outlook, without being in your way.

**The hidden window a draft needs.** Every draft is written in a compose window, and in an Outlook with no window, closing that compose window ended Outlook even with agents connected (measured on Office LTSC 2021, and in 40 of 40 drafts on Office LTSC 2024). So the first draft written in an Outlook with no window adds one hidden Outlook window of its own, a "lifetime pin", and every agent session then shares it. Connecting adds none, a session that only searches and reads never makes one, and with your Outlook open no draft needs one.

**What you may see.** In an Outlook with no window, Word lends a compose window its editor only after one compose window has been activated in that Outlook. So the first draft after each start of a window-less Outlook shows its compose window near the top left of the screen for a fraction of a second (80 to 650 ms on Office LTSC 2024). In ten such starts, five on Office LTSC 2024 and five on Office LTSC 2021, none of the 40 drafts after the first ones showed a window, and no draft activated one while Outlook had one open; should Outlook refuse a draft its editor, that draft shows its window too. On the test machines it took neither the foreground nor a single key from a person typing in another program while it showed. Where Windows' default foreground lock of 200 s is in effect, which the test machines do not have, it took the foreground once in 12 such drafts made after more than 200 s without input, and left it on a hidden Outlook window. `Docs/research/q149-draft-text` has the measurements.

**What a recipient without Outlook gets.** A draft leaves as an ordinary mail, with its formatting and the picture of its signature in place (101 of 101 drafts read as they left on Office LTSC 2024, and the same on Office LTSC 2021). The exception is a reply to a mail that somebody sent as Outlook rich text, or a forward of one: it can leave as plain text with an attachment `winmail.dat`, exactly as it does when you make it by hand in Outlook.

**If you type in Outlook itself while an agent makes a draft**, the keys of up to a second go into the hidden draft instead of where you were typing. OutlookAI takes them out of the draft's recipients and subject again and checks its text, so the draft is right, but what you were typing misses them. Your keys in any other program are not touched.

**Every draft is read back.** After saving a draft, or a change to one, OutlookAI opens it again from your mailbox and compares it with what was asked: the text, the signature, the quoted mail, the subject, the recipients and the attachments. If something differs, your assistant gets an error that names it, and the draft is not opened as if it were finished. When the text of a draft you have open differs, you may have typed that yourself during the change, so your assistant is told to ask you before it replaces the text.

How the lifetime behaves:

- **While any agent session is connected**, the window-less Outlook keeps running.
- **When the last agent session ends**, it closes the hidden window, whichever session made it, and an Outlook with no other window ends at once. While another session is still connected the hidden window stays, so no session's Outlook ends under it.
- **When you exit Outlook** - File > Exit, or closing the last window you opened over it - the connected sessions close the hidden window, so Outlook ends as you asked. The server starts Outlook again, without a window, the next time an agent needs mail.
- **A session whose process was killed** cannot close anything. The sessions still connected take its hidden window over, or the next session to start does, and the last of them closes it. Until one does, File > Exit ends Outlook. `outlook_health` lists the sessions attached to Outlook, the hidden window and who made it, and says what will end Outlook.
- **Want a normal Outlook?** Launch Outlook the usual way: the same process becomes a full windowed Outlook within a second or two - unless that Outlook has stopped responding, when Windows hands your launch to it and nothing appears: see [Outlook does not open, or an agent says Outlook is not responding](#troubleshooting).
- **Just after Outlook starts**, whoever started it, the server opens none of its mailboxes for about 20 seconds: until Outlook is at least 20 seconds old, the OutlookAI add-in has finished starting inside it, and Outlook is idle. A mail tool that is called meanwhile, a search too, waits until Outlook is ready and then does what it was asked. One that goes on past 45 seconds answers that it is still running, and the agent fetches the result when it is there. Only one agent session starts Outlook at a time; the others wait for it.
- **Closing your Outlook window** ends Outlook within seconds even while agent sessions are connected - since Outlook 2007 SP2, programs cannot keep Outlook alive after the user closes it.
- **With no hidden window and nothing connected**, a window-less Outlook ends by itself after a delay. It took about 11.5 minutes on Office LTSC 2021, measured once; it has not been measured on Office 2024. A session that only read, and started Outlook, leaves it to end that way.
- The server never quits or kills Outlook. It closes only the hidden window an OutlookAI session made, recorded by its window handle, and never a window you can see.

One rule for other automation on the machine: do not call `Application.Quit()` while agent sessions are attached to a window-less Outlook. Outlook then parks, waiting for them, until they end, and an Outlook held by a pin is not ended by `Quit()` at all. Prefer File > Exit, or stop the agent sessions first.

---

## Limitations

The compose sidebar is focused on email composition assistance. The following are **not** supported there:

- **No verified model capability check** — OutlookAI can tell you it does not recognise a model id, but it cannot verify what a model supports. Capability data lives behind an Anthropic API key this product deliberately does not require.
- **No per-account or per-recipient prompts** — Prompt text and the quick-button set are one shared configuration; they cannot vary by mail account, recipient or folder.
- **No preview before applying** — AI results are written directly into the email draft. There is no intermediate preview/accept/reject step.
- **No undo button** — Ctrl+Z in the draft takes back a whole AI edit in one step and brings back what you had. When the AI also changed the signature, that is a second step.
- **No more than about 18 MB of pictures and PDFs at once** — More than that Claude Code leaves out without a word, so OutlookAI leaves out the largest itself and names them.
- **No saved one-off instructions** — Quick buttons hold instructions you reuse (see [Editable Prompts and Quick Buttons](#editable-prompts-and-quick-buttons)), but the free-text instruction box itself keeps no history or templates, so a one-off instruction must be typed each time.
- **No reading or summarizing received emails in the sidebar** — The sidebar only works in compose mode (new, reply, forward). Reading, searching, and summarizing received mail is what the [MCP server](#mcp-server-mail-search-reading-and-drafting-for-ai-agents) provides, through an agent like Claude Code.
- **No full rich-text control** — The AI sets bold, italics, links and lists. Fonts, colors, headings and new tables are yours to add in Outlook's editor.
- **No Outlook for Mac, Outlook on the web, or new Outlook** — Only classic desktop Outlook (2016, 2019, 2021, 2024) on Windows is supported. The classic Outlook of a Microsoft 365 subscription is the same program, but OutlookAI has never been tested on it.
- **No keyboard shortcuts** — OutlookAI adds none: an action is a press of a button in the sidebar.
- **No offline mode** — Requires an internet connection and an active Claude subscription.

---

## Requirements

| Requirement | Details |
|---|---|
| **OS** | Windows 11, Windows 10, or Windows Server 2019/2022/2025. On Windows 10, Microsoft supports .NET 11, on which the [mail server](#mcp-server-mail-search-reading-and-drafting-for-ai-agents) runs, [only for the LTSC and Enterprise editions](https://learn.microsoft.com/dotnet/core/install/windows). OutlookAI is tested on Windows 11 only |
| **Outlook** | Classic desktop Outlook 2016, 2019, 2021 or 2024. The classic Outlook of a Microsoft 365 subscription is the same program and should work, but is not tested. The new Outlook does not run add-ins of this kind. |
| **Runtime** | .NET Framework 4.8 or later 4.x - part of Windows 10 since version 1903, of Windows 11 and of Windows Server 2022 and later. Setup does not install it: when it is missing, setup says so and where to get it |
| **VSTO Runtime** | [Visual Studio Tools for Office Runtime](https://aka.ms/VSTORuntimeDownload) (inside the installer, and installed automatically if missing — requires admin elevation) |
| **.NET 11 Runtime** | Base runtime only (`Microsoft.NETCore.App` 11.x), required by the [mail server](#mcp-server-mail-search-reading-and-drafting-for-ai-agents), not by the add-in. The installer downloads the server's own copy into `%LOCALAPPDATA%\OutlookAI\dotnet` on every install and update — no admin elevation, nothing machine-wide. A machine-wide .NET 11 ([download](https://dotnet.microsoft.com/download/dotnet/11.0)) works too. OutlookAI 3.1.0.325 installed .NET 10 for the whole machine; OutlookAI no longer needs it, and if no other program does, you can remove it in Windows Settings. |
| **Claude Code CLI** | [Install instructions](https://code.claude.com/docs/en/setup) — requires a Claude Pro or Max subscription. Install it with the native installer: the add-in looks for the CLI at `%USERPROFILE%\.local\bin\claude.exe`, which is where that installer puts it. |

---

## Getting Started

### Claude Code Setup

1. Install the Claude Code CLI with the [native installer](https://code.claude.com/docs/en/setup) — run this in PowerShell:
   ```powershell
   irm https://claude.ai/install.ps1 | iex
   ```
   It needs no Node.js, and it installs to `%USERPROFILE%\.local\bin\claude.exe` — the path the add-in looks for. An npm or WinGet install puts `claude` somewhere else and the add-in will not find it.
2. Sign in with your Claude subscription — run `claude` and follow the browser prompt:
   ```
   claude
   ```
3. Verify it works:
   ```
   claude -p "Hello"
   ```
   This should print a response. If it does, you're ready to install the add-in.

### Installation

1. Close Outlook, and download the latest `.exe` installer from [GitHub Releases](../../releases/latest)
2. Run the installer — it installs for your own Windows user and needs no administrator rights. Windows SmartScreen may warn that it does not know the publisher, for the reason given in step 4: choose **More info**, then **Run anyway**
3. If the VSTO Runtime is missing, the installer, which carries it, installs it: the only step that asks for admin elevation. If .NET Framework 4.8 is missing, the installer says so and where to get it; install it and run the installer again. The mail server's .NET 11 runtime it downloads into your profile, without elevation
4. Open Outlook. The first time it starts after installing, Office shows a **Microsoft Office Customization Installer** dialog headed *"Publisher cannot be verified"* — click **Install**. This is expected, not an error: OutlookAI is signed with its own certificate rather than a commercial one, so Office cannot vouch for the publisher. You are asked once per machine; **Don't Install** leaves the add-in permanently unloaded. [Troubleshooting](#troubleshooting) explains the prompt in full, with the certificate thumbprint if you want to verify it before clicking.
5. Start a new mail: the AI Assistant sidebar opens beside it, and the **AI Assistant** button in the ribbon hides and shows it
6. The [mail server](#mcp-server-mail-search-reading-and-drafting-for-ai-agents) is installed alongside the add-in and registered in the AI apps on your PC, Claude Code among them. **OutlookAI Settings**, behind the **Settings** button on Outlook's **Home** tab, shows each one on its **AI apps** tab, where you can switch an app off, or add the server to a single project with **Add to a specific project…**. See [Setup and Registration](#setup-and-registration).

The installer registers the add-in directly via the Windows registry and installs the signing certificate to your Trusted Publishers store. The program lands under `%LOCALAPPDATA%\OutlookAI\Setup` — the add-in at the top level, the mail server in the `McpServer` subfolder, its registrar in `RegisterAI` — and the mail server's .NET runtime beside it, in `%LOCALAPPDATA%\OutlookAI\dotnet`; no admin rights are needed for the install itself. OutlookAI is installed for the Windows user that the installer names on its page, so do not run it as administrator with the password of another account. To uninstall, use Add/Remove Programs; that removes the .NET runtime, OutlookAI's entries in your AI apps and its copies of changed contacts too, so those changes cannot be undone any more. If Outlook is open, the uninstaller asks you to close it before it changes anything. If an update is being installed at that moment, it asks you to try again once that has finished. Uninstalling leaves the audit log, the start log, the signature backups and the saved attachments in `%LOCALAPPDATA%\OutlookAI`, and your OutlookAI settings in the registry - your prompts, your quick buttons, your Outlook tuning preferences and the mail-server registration state - so a reinstall picks up where you left off, and your own prompt text is never thrown away. Your Outlook configuration itself is never reverted either.

### Building from Source

**Prerequisites:**
- Visual Studio 2026
- Office/SharePoint development workload
- .NET desktop development workload
- .NET 11 SDK (for the mail server, and for `OutlookAI.Core`, which the add-in references)

**Steps:**
1. Clone this repository
2. Open `OutlookAI.slnx` in Visual Studio - the add-in and `OutlookAI.Core`, which it references
3. Restore NuGet packages
4. Build > Rebuild Solution

The project uses MSBuild to generate VSTO manifests and Inno Setup for the installer. Releases are built, tested, signed and published from the maintainer's machine by `Tools/Publish-Release.ps1` (a dry run unless given `-Execute`); there is no CI.

**Which build your Outlook loads.** Building inside Visual Studio registers the build with your Outlook and marks it as trusted, as VSTO projects always have — F5 debugging needs that — and leaves Outlook pointed at `bin\Debug` afterwards. A build outside Visual Studio (`msbuild` on a command line) registers nothing and writes no trust entry, so it never changes the add-in your Outlook loads, and cleaning it never removes one. To try a build in your own Outlook, for instance before a release:

```
powershell -File Tools\Switch-AddInBuild.ps1 -Commit <commit> -Execute   # build it, copy it to %LOCALAPPDATA%\OutlookAI\DevBuilds\, register the copy
powershell -File Tools\Switch-AddInBuild.ps1 -Restore -Execute           # put the installed release back
powershell -File Tools\Switch-AddInBuild.ps1 -Status                     # which build Outlook will load, and whether it will ask to trust it
```

Without `-Execute` the first two only show what they would change. The dev build is copied out of the build folder first, so later builds cannot change it underneath you; it carries version 99.99.99.0, so the add-in's updater leaves it alone; and it does not include the mail server. Changes take effect the next time Outlook starts — the script never starts or closes Outlook.

The mail server is a separate .NET 11 project built with `dotnet`, not through the Visual Studio solution — see [`McpServer/README.md`](McpServer/README.md) for its build, test, and registration instructions. The release build publishes it (framework-dependent, win-x64) into the installer payload and stamps it with the **same version as the add-in**, so one release produces one version across the whole product; local developer builds of both carry `99.99.99.0`, which is also the marker the auto-updater uses to leave a developer build alone.

---

## Usage

### Opening the Assistant

1. Open Outlook and start composing an email (New, Reply, or Forward): the sidebar opens by itself on the right side
2. Click the **AI Assistant** button in the ribbon to hide the sidebar, and again to show it

Each new email starts clean: no instruction, no edit history and no context of an earlier one.

### Using Quick Actions

1. Write your email draft in the Outlook editor
2. Click any Quick Action button - the six shipped ones are Proofread, Revise, Shorten, Lengthen, Formal and Friendly, plus whatever you have added or renamed yourself
3. The AI reads your current draft, processes it, and replaces the draft text with the result
4. Your quoted thread is preserved automatically, and so is your signature, unless the AI finds one that suits the mail better (see [Quick Actions](#quick-actions))

### Drafting a New Email

1. Type your instructions in the text box (e.g., "Write a thank-you email to John for the meeting yesterday")
2. Click **Draft new email** - and once more within 5 seconds if the draft already holds something, because it is replaced
3. The AI composes the email from scratch based on your instructions
4. If you're replying or forwarding, the AI sees the quoted thread for context

### Editing the Current Draft

1. Type an instruction in the text box (e.g., "Make it shorter", "Add a paragraph about the budget")
2. Click **Edit current draft**
3. The AI modifies the draft according to your instruction
4. Repeat as many times as needed — each edit builds on the conversation history

### Editing a Selection

1. Highlight specific text in the Outlook email editor
2. Type an instruction in the text box (e.g., "Make this more formal", "Translate to French")
3. Click **Edit selection only**
4. Only the selected text is modified; everything else remains unchanged. In a table, select text inside one cell, or text above or below the table together with the whole table

### Inline Responses

The assistant works with Outlook's inline response feature (replying directly from the reading pane):

- The **AI Assistant** button appears in the inline response ribbon
- The sidebar opens in Outlook's main window
- All features (quick actions, drafting, editing, selection editing) work identically
- The sidebar hides when you close the inline response

---

## How It Works

OutlookAI invokes the Claude Code CLI (`claude`) as a subprocess. Several integration approaches were evaluated:

| Approach | Tradeoff |
|---|---|
| Persistent subprocess with NDJSON protocol | One conversation for each draft: pictures and files are sent and paid for once, and a later request is short. Needs protocol handling, process lifecycle management, and crash recovery |
| Claude Agent SDK via HTTP bridge | Same latency benefit, but adds a Node.js middleman process, ~150 MB of deployment overhead, and an extra IPC hop |
| MCP server mode (`claude mcp serve`) | Designed for tool integration, not prompt-response — adds ~300 lines of JSON-RPC client code for no benefit in this use case |
| Fire-and-forget subprocess (`claude -p`) | Simple, but every request starts from nothing and has to bring everything again |

OutlookAI keeps **one `claude -p` process for each open draft**, started by its first request. A message is one line of JSON on its stdin, with the pictures and files in it, and OutlookAI reads the events it prints until the answer. The process ends with the draft, with Outlook, an hour after its last answer and after a request that failed; the next request then starts another and sends everything again. The choice of a signature is a question by itself, in a process that ends with the answer. No process is started ahead of time.

**Technical details:**
- CLI path: `%USERPROFILE%\.local\bin\claude.exe` — the native installer's location, which is the only path searched (PATH is not consulted)
- CLI arguments: `-p --input-format stream-json --output-format stream-json --verbose --include-partial-messages --tools "" --strict-mcp-config --no-session-persistence --settings {"env":{"CLAUDE_CODE_EFFORT_LEVEL":"max","CLAUDE_CODE_DISABLE_ATTACHMENTS":"1","DISABLE_COMPACT":"1"},"permissions":{"deny":["Read(//**)","Read(~/**)","Read(/**)","Read(**)"]}} --max-turns 1 --effort max`, and ` --model <value>` unless you let Claude Code decide
- No tools, no MCP servers, no saved transcript, no file read because a mail names it with `@`, and an empty working folder, `%LOCALAPPDATA%\OutlookAI\claude-work`
- Time: no limit on a request that works. One that gives no sign of life for 15 minutes is ended (`HKCU\Software\OutlookAI\RequestTimeoutSeconds`, in seconds, changes that)
- Output: one JSON event a line; the answer is the `result` of the last one
- By default the system prompt instructs Claude to return only the draft text — no comments, no HTML, no code fences. That instruction is editable (see [Editable Prompts and Quick Buttons](#editable-prompts-and-quick-buttons)); the editor warns before you save a preamble that drops it, because it is what keeps fences and tags out of your mail

---

## Troubleshooting

<details>
<summary><strong>"Publisher cannot be verified" when Outlook first starts</strong></summary>

The first time Outlook starts after installing, Office shows a dialog like this:

> **Microsoft Office Customization Installer**
>
> Publisher cannot be verified. Are you sure you want to install this customization?
>
> - **Name:** OutlookAI
> - **From:** `file:///C:/Users/<you>/AppData/Local/OutlookAI/Setup/OutlookAI.vsto`
> - **Publisher:** Unknown Publisher
>
> *While Office customizations can be useful, they can potentially harm your computer. If you do not trust the source, do not install this software.*
>
> **[Install]**  **[Don't Install]**

This is expected on every machine, and it is Office asking a normal question rather than reporting a fault. Click **Install**: the add-in loads within a few seconds, Office records the decision for that install path, and the prompt never appears again on this machine. Clicking **Don't Install** means the add-in never loads at all (see the next section).

**Why it happens.** OutlookAI's manifests are signed with a self-signed certificate (`CN=OutlookAI`) rather than a commercial code-signing certificate, and the installer imports it into your **Trusted Publishers** store — the store Office consults. A self-signed certificate is its own root, though, and Windows will not silently trust a new root certificate. The chain therefore cannot be validated, and Office reports the publisher as unverified. Adding the certificate to the Trusted Root store instead was tested and rejected: Windows raises its own, more alarming confirmation for that, and it would hang unattended background updates.

If setup says that it could not add the certificate to the publishers you trust, OutlookAI works all the same: Outlook asks this same question.

**Want to verify it first?** Compare the certificate thumbprint shown under **More Details** before clicking Install:

```
2578F7B8 69383572 E751DD6B 61B5374C 55C6E995
```

That is the same thumbprint the [built-in updater](#automatic-updates) pins when it verifies a downloaded update.

Because that one certificate also signs the installer, Windows SmartScreen may warn the first time you run the downloaded `.exe`.

**Asked to delete an old certificate?** OutlookAI 1.0.0.1 to 2.3.1.111 was signed with another certificate, whose private key has leaked, so every install, update and uninstall removes the trust your PC still has in it. When it is among your own trusted root certificates, Windows asks you about it in a window titled **Root Certificate Store**, after a message from setup: answer **Yes**. Its thumbprint begins with `E2050606`. A silent update asks nothing and leaves that one for the next time you run the installer.
</details>

<details>
<summary><strong>Clicked "Don't Install" — the add-in does nothing</strong></summary>

**Symptom:** the installer finished successfully and the files are in `%LOCALAPPDATA%\OutlookAI\Setup`, but Outlook shows no **AI Assistant** button in the ribbon and no sidebar, as if nothing had been installed. Answering **Don't Install** to the *"Publisher cannot be verified"* prompt (see the previous section) declines the add-in itself, so Outlook loads none of it.

To recover:

1. Close Outlook and start it again
2. When the **Microsoft Office Customization Installer** dialog appears, click **Install**
3. The add-in loads within a few seconds, and the prompt does not come back

If the prompt does *not* reappear, Office already has a recorded decision for that install path. Those decisions are kept under `HKCU\Software\Microsoft\VSTO\Security\Inclusion` — check whether a stale entry for `OutlookAI.vsto` is still there from an earlier install. Clearing that entry restores the prompt on the next Outlook start; it does not skip it.
</details>

<details>
<summary><strong>Add-in doesn't appear in the ribbon</strong></summary>

- Restart Outlook
- Check File > Options > Add-ins — look for OutlookAI in the list
- If it's listed under "Disabled Application Add-ins", re-enable it (see next section)
- If Outlook asked *"Publisher cannot be verified"* on its first start and you answered **Don't Install**, the add-in was declined and never loaded — see the sections above
</details>

<details>
<summary><strong>Add-in keeps getting disabled</strong></summary>

The installer sets a `DoNotDisableAddinList` registry key to prevent Outlook from disabling the add-in. If it was disabled before installing the latest version, reinstalling should clear it. If the issue persists:

1. File > Options > Add-ins
2. At the bottom, change the dropdown to "Disabled Items" and click **Go**
3. Select OutlookAI and click **Enable**
4. Restart Outlook
</details>

<details>
<summary><strong>"Untrusted" or security errors</strong></summary>

This is not the first-start *"Publisher cannot be verified"* prompt, which is expected and covered above. The installer automatically adds the signing certificate to your Trusted Publishers store. If you still see trust errors:

1. Run the certificate install manually:
   ```
   certutil -f -user -addstore TrustedPublisher "%LOCALAPPDATA%\OutlookAI\Setup\OutlookAI.cer"
   ```
2. If files are blocked by Windows SmartScreen, unblock them:
   ```powershell
   Get-ChildItem -Path "$env:LOCALAPPDATA\OutlookAI\Setup" -Recurse | Unblock-File
   ```
3. Restart Outlook
</details>

<details>
<summary><strong>"Claude Code was not found" error</strong></summary>

Claude Code was not found at `%USERPROFILE%\.local\bin\claude.exe`. That is the only path the add-in searches, so an npm or WinGet install produces this error even when `claude` works fine in your terminal — those methods install elsewhere.

1. Install Claude Code with the [native installer](https://code.claude.com/docs/en/setup) — in PowerShell: `irm https://claude.ai/install.ps1 | iex`
2. Sign in by running `claude`, and try again in the sidebar - Outlook needs no restart
</details>

<details>
<summary><strong>"Your Claude Code does not know ..., which OutlookAI needs" error</strong></summary>

Your Claude Code is probably too old. Run `claude update` in PowerShell, then try again in the sidebar.
</details>

<details>
<summary><strong>"You are not signed in to Claude Code" error</strong></summary>

1. Open PowerShell and run `claude` — it opens a browser to sign in (inside an existing session, use `/login`)
2. Sign in with your Claude Pro or Max subscription
3. Try again in the sidebar - Outlook needs no restart
</details>

<details>
<summary><strong>The mail tools aren't available to my agent</strong></summary>

Open **OutlookAI Settings** (the **Settings** button on Outlook's **Home** tab) and read your app's lines on the **AI apps** tab — they name the actual cause:

- the app's switch is off — tick **Keep OutlookAI registered in …**, or add the one project you need with **Add to a specific project…** (see [Setup and Registration](#setup-and-registration)).
- the .NET 11 runtime the mail server needs is not on this PC — setup could not put it in place: no internet when it ran, the download failed, or the disk was full. OutlookAI tries again at every Outlook start, so with internet and room on the disk it is enough to restart Outlook and wait a few minutes. If that does not help, install the base runtime from [dotnet.microsoft.com](https://dotnet.microsoft.com/download/dotnet/11.0), then restart Outlook. The log of the last try is `%LOCALAPPDATA%\OutlookAI\dotnet-setup.log`.
- the app is not found on this PC — install it (for Claude Code see [Claude Code Setup](#claude-code-setup)) and restart Outlook.
- *"No installed OutlookAI was found"* — you are running a developer build of the add-in; register a built server yourself (see [Setup and Registration](#setup-and-registration)).
- the app's configuration could not be read — OutlookAI refuses to touch a file that does not parse, and the line names it. Fix or restore the file, then press **Apply now**.

If the project you are working in has its own `.mcp.json`, also check that you approved the server the first time Claude Code asked — until then the entry is present but not used.

Then start a fresh agent session — Claude Code reads its MCP configuration at session start, so an already-running session will not pick up a repaired registration. Asking the agent to run `outlook_health` reports the same state from the server's side.
</details>

<details>
<summary><strong>Outlook does not open, or an agent says Outlook is not responding</strong></summary>

**Symptom:** you start Outlook and nothing appears, or an agent reports `OutlookUnresponsive`: Outlook is running without a window and has stopped responding, or has not finished starting.

**Why it happens.** When an agent needs mail and Outlook is closed, OutlookAI's mail server starts Outlook *without a window* (see [Outlook Lifetime and the Tray Icon](#outlook-lifetime-and-the-tray-icon)). If that Outlook hangs - on 2026-11-15 one deadlocked while its add-ins were still starting - you cannot see it or close it, and every time you start Outlook, Windows hands the start to the hung one, so nothing opens. It does not fix itself, and OutlookAI never ends Outlook for you.

**What the agent tells you.** The message names what is stuck and why, the Outlook process's ID (PID), how to end it, and what ending it can cost. `outlook_health` shows the same: the process, when it started, whether OutlookAI started it, whether it ever showed a window, since when it has not responded, and which start-up step OutlookAI's connection is in.

**To end it:**

1. Open Task Manager (Ctrl+Shift+Esc) and go to **Details**
2. Select **OUTLOOK.EXE** with the PID from the message (Outlook runs only once per user, so there is normally one)
3. Click **End task**, then start Outlook again

**What ending it can cost:** text typed in an open compose window that was not saved as a draft is lost; mail waiting in the Outbox is sent when Outlook runs again; and if Outlook was writing its data file (.ost or .pst) at that moment, the next start can take longer while it checks the file, or offer to start in safe mode. You can also ask the agent to end it for you, if it has a way to.

**Reporting it.** If it happens again, OutlookAI's start log helps us find out why: `%LOCALAPPDATA%\OutlookAI\outlook-start.log` records every step of starting Outlook and every time Outlook was found not responding, and holds no mail content. Attach it to a report on the project's GitHub issues.
</details>

<details>
<summary><strong>"Claude Code gave no sign of life for 15 minutes" error</strong></summary>

A request has no time limit while it works: the sidebar shows how long it has been running, and **Stop** ends it. Only a request that gives no sign of life at all for 15 minutes is ended, with this message. Your draft stays as you have it.

- Check your internet connection
- Verify Claude Code works independently: `claude -p "Hello"`
- Claude may be temporarily overloaded — try again in a moment. A request after a failed one starts a new Claude Code process
</details>

<details>
<summary><strong>"Rate limit reached" error</strong></summary>

You've hit Claude's rate limit for your subscription tier. Wait a moment and try again.
</details>

<details>
<summary><strong>Upgrade fails or add-in doesn't update</strong></summary>

The installer replaces the whole install directory and re-registers the add-in on every run. It stops the mail servers that run from there first, so an active agent session does not block an upgrade. It cannot stop the mail server of an AI app that runs as administrator, and it changes nothing while such a server, or a window that shows a folder in the install directory, keeps that directory in use. Outlook does not have to be closed for it, but goes on with the version it had until you close it and open it again. It does not start either while your drive has less than 64 MB free, and says so. An automatic update that found the directory in use tries again after the next Outlook, and says what is in the way when that is refused too: close that and click **Retry**. Without an answer that message closes by itself after five minutes, and the update after it asks again. If an upgrade still seems stuck:

1. Close Outlook
2. Delete the install directory: `%LOCALAPPDATA%\OutlookAI\Setup`
3. Delete the registry key: `HKCU\Software\Microsoft\Office\Outlook\Addins\OutlookAI`
4. Run the installer again
</details>

<details>
<summary><strong>OutlookAI is gone after an update that was cut off</strong></summary>

**Symptom:** a power cut, or an "End task" in Task Manager, stopped an update while it copied its files. Outlook then opens without the **AI Assistant** button and without the sidebar, your AI apps cannot start the mail server, and nothing says why.

Download the installer from the [Releases page](../../releases/latest) and run it. It finds what the cut-off update left and puts a whole OutlookAI in its place; your settings, prompts and sign-ins are as they were. Outlook cannot do this for you, because the part that looks for updates is in the add-in itself.

This can only happen in the second or two in which the files are copied. An update that you cancel, or that ends for any other reason, puts the version you had back by itself.
</details>

<details>
<summary><strong>Update check shows an error</strong></summary>

Click the "update error" link at the bottom of the sidebar to see the full error message. Common causes:

- No internet connection
- GitHub API rate limiting (the add-in uses ETags to minimize this)
- Firewall blocking `api.github.com`
</details>

---

## License

OutlookAI is **source-available** under a **bespoke variant of the Functional Source License 1.1 (MIT Future License)**, modified so that each version also becomes available under the **MIT License** on the **fifth** anniversary of its release, not the second. Until then you may use, copy, modify and redistribute it for any purpose except a competing commercial product or service; your own internal use, non-commercial education and research, and professional services for someone who uses it are expressly allowed.

It is not the canonical FSL, and must not be referred to by, or distributed under, the SPDX identifier `FSL-1.1-MIT`. Where an SPDX expression is required, use `LicenseRef-OutlookAI-FSL-1.1-MIT-5yr`. The terms are in [LICENSE](LICENSE), and they prevail over this summary.

**Every release up to and including v3.1.0.325 was published under the MIT License, and stays under it for whoever has it**, as does the source up to the commit that changed the licence. That commit, everything after it, and every release from the next one on are under the licence above.

This project is inspired by [OutlookAI by kirklandsig](https://github.com/kirklandsig/OutlookAI), which is licensed under the [MIT License](https://github.com/kirklandsig/OutlookAI/blob/master/LICENSE). It began as a fork of that project, as a note at the end of [LICENSE](LICENSE) records.

Setup puts the licence in OutlookAI's folder as `LICENSE.txt`, beside [THIRD-PARTY-NOTICES.txt](THIRD-PARTY-NOTICES.txt), which names every program file it carries for that folder that OutlookAI did not build and where each comes from, reproduces in full the licence of every package among them, and says what else setup brings: Microsoft's .NET 11 runtime, the Office runtime's installer and Inno Setup's uninstaller. The notices of other people's code that 25 of those packages carry are beside it, in `package-notices`, as the packages ship them.

## Acknowledgments

- [kirklandsig/OutlookAI](https://github.com/kirklandsig/OutlookAI) — Original project that inspired this one
- [Claude Code](https://code.claude.com/docs/en/overview) — AI backend
