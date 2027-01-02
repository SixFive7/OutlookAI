# Manual checks before a release

**For the owner, by hand, on his own PC and mailbox: about 51 minutes** (an estimate), the first five checks
about 31 of them. They show what no test machine can: your own Office, the real Claude, and writing in an
Exchange mailbox that is shared with you.

**Only the owner does them, never an agent**, because they write in a real mailbox. An agent asks whether they
have been done; that is all.

**What you need:** Outlook closed, and a phone or a web mailbox that reads one of your own addresses outside
Outlook. For checks 6 to 8 also a mailbox S that is shared with you (Full Access and Send on Behalf, not an
account of its own) and has an Archive folder, and an address X that you may NOT send on behalf of. Keep the
installer of the version you have now: when a check fails, that is the way back. Begin every subject with
`[OutlookAI-D2]` and send only to yourself, and the one test mail of check 7 to S.

Checks 3 to 5 need, in OutlookAI Settings, the buttons **Proofread** and **Lengthen**, the tick at **Give Claude
the pictures and attachments of your draft**, and Claude Code switched on. Put back afterwards what you changed for
them.

A check that fails holds the release until it is understood. Write down what the pane or the AI said.

## The program

1. **The update** (5 minutes). With Outlook closed, start `OutlookAI-v<version>.exe` from
   `.work\release\v<version>\`, which the dry run of the release made. If Windows asks about an old
   certificate under **Root Certificate Store**, answer Yes. Then open Outlook.
   *See:* **OutlookAI Settings**, behind the **Settings** button of the **OutlookAI** group on the **Home** tab,
   shows the new version on its **Updates** tab, and your model, prompts, buttons and Outlook settings are as they
   were. On a narrow screen that group is behind the **...** at the end of the ribbon. The **AI apps** tab says
   nothing of a .NET runtime that is missing. Setup has fetched it from Microsoft, about 40 MB, unless this PC had
   it already.
2. **The switch per AI app** (3 minutes). In OutlookAI Settings, tab **AI apps**.
   *See:* a switch for each of Claude Code, Codex and DeepSeek Harness, with a line under it that says what
   the app holds, or that it is not on this PC. Turn one off: the line changes with it, and a new conversation
   in that app has no mail tools. Turn it on again: the tools are back in the next new conversation. A
   conversation that was open keeps what it had.
3. **The pane** (13 minutes). Open a reply to a long mail and write three sentences with a spelling mistake.
   - Press **Proofread** and type another sentence while Claude works. *See:* the running time counts; then
     "Incorporating changes since the last AI call..."; in the end the draft has the correction AND your new
     sentence, and the signature and the quoted mail are whole. Then press Ctrl+Z, twice when the AI also chose
     another signature: your own text is back.
   - Press **Lengthen**, and **Stop** after a few seconds. *See:* "Stopped. Your draft stays as you have it.",
     and it does.
   - Type an instruction and press **Draft new email**. *See:* nothing is replaced; the button reads "Replace
     the draft? Press again" for 5 seconds. Press it again within that time: a new text comes.
   - In a new mail of your Exchange account, paste a photo of your phone into the text, turn it once with **Rotate**
     and crop a part away. Attach a PDF with a price in it. Type "Write what you see in the picture, and the
     price in the PDF" and press **Edit current draft**. *See:* "1 picture and <the PDF's name> go to Claude", and
     an answer that is right about both, with the photo upright and nothing in it from the part you cropped away.
     Press again: "1 picture and <the PDF's name> were already sent".
     *Why by hand:* the test machines never ask the real Claude.
   - Select a mail to yourself in the list and press **Reply** in the reading pane, so that the reply opens there and
     not in a window of its own. Type two sentences in the reply and "Make it shorter" in the pane, and press **Edit
     current draft**. *See:* the pane stands beside that window; the new text stands in the reading pane, above the
     signature and the quoted mail; Ctrl+Z puts yours back, twice when the signature changed too. Type the instruction
     again, press **Edit current draft**, and **Pop Out** while Claude works. *See:* the reply is in a window of its
     own with your text as it was, and the pane there says that the request ended with it. Close it, and answer No when
     Outlook asks to save it.
     *Why by hand:* the Outlook of every test machine opens a reply in a window of its own.

## The mail server

Start Claude Code in a PowerShell window with these two commands. The first one makes OutlookAI answer after
1 second instead of 45, in that window only, so that slow calls are certain to happen. Close the window after
check 5.

    $env:OUTLOOKAI_ANSWER_WITHIN_MS = '1000'
    claude

4. **A search with an answer, and a slow call** (3 minutes). Ask for something you know is in your mail: "Which
   mail did I get about ... last month, and what did they want?"
   *See:* the right mail, with its sender and date, and an answer from its text. When a tool takes longer than
   the second, it answers `still_running`, and Claude fetches the result with `wait_for_result` by itself. No
   call ends in an error.
5. **A new mail and a reply with your signature, read outside Outlook** (7 minutes). "Make a new mail to <your
   address> with a bold word and a list in it, and my signature. Then a reply to <a mail with formatting that you
   sent yourself>, also with a bold word, a list and my signature." Read both drafts, then: "Send them both."
   *See:* one draft each, also when the call was slow, with a signature that is right on screen. Claude shows
   you the account, the recipients, the subject and the text, and the attachments when there are any, and asks
   before it sends. On your phone both mails have the bold word and the list, the picture of your signature
   stands in its place when it has one, and there is **no attachment `winmail.dat`**.
   *Why by hand:* whether a draft leaves as normal mail depends on the Office that made it, and the test machines
   have Office LTSC 2024 and 2021.

## A mailbox that is shared with you

Ask for each step in plain words; the names of the tools and their answers are there to check it by. No test
machine writes in a shared mailbox.

6. **Send on behalf** (6 minutes). A new draft to yourself, sent with `sent_on_behalf_of` = S; then the same
   with X.
   *See:* the first arrives as you on behalf of S, and the answer's `sentOnBehalfOf` is S. For X a
   non-delivery report comes back and nothing is delivered. *Fail:* it is sent AS S, or the mail for X
   arrives, or nothing at all comes back for X while the tool said `sent`.
7. **Reply to a mail in S** (4 minutes), and ask to send that reply. Take a mail that you have just sent to S
   yourself, so that the reply could reach nobody but you.
   *See:* the draft is in the Drafts of S, in its conversation, with quote and signature. `send` refuses with
   `no_sending_account`, with `sent_on_behalf_of` = S too, and gives no `confirm_token`.
8. **Change it, throw it away, archive, and undo** (6 minutes). Have that draft changed (`update_draft`),
   discarded (`discard_draft`) and brought back (`move_mail`). Then have your test mail in S archived
   (`archive_mail`) and brought back.
   *See:* the change is in the draft; the discarded draft is in the Deleted Items the answer names; the
   archived mail is in the Archive of S itself, not in yours, and no new folder appeared; both come back.
9. **Clean up** (4 minutes). Delete the `[OutlookAI-D2]` mails yourself, in Outlook, and ask: "What did you do
   to my mail in the last hour?"
   *See:* the Outbox is empty, nothing with that subject is left in S, and the answer, from OutlookAI's audit
   log, has a line for every draft, send, move and archive above.

## What no check covers

None of these holds a release:

- **Microsoft's download of .NET over a real network** is first seen in check 1, and only when this PC does not have
  that .NET yet: the update is practised on machines without a network. If it fails, setup says so, the pane works all
  the same, and OutlookAI tries again at every Outlook start.
- **A real power cut during an update.** A setup that is ended by force while it writes its files stands for it: run
  again, the installer makes OutlookAI whole.
- **A disk without room for one more file.** Setup asks for more room before it sets the installed version aside, when
  it finds less than 64 MB free.
- **A PC with an ARM64 processor.** The mail server and its .NET are made for x64 processors, which Windows 11 on ARM
  imitates; nobody has seen OutlookAI run there.
