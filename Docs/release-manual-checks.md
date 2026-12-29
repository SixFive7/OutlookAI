# Manual checks before a release

**For the maintainer, by hand, on his own PC and mailbox: about 51 minutes** (an estimate, not measured),
the first five checks about 31 of them. These checks show what no test machine can: his Office, which is not
the Office LTSC 2021 and 2024 of the test machines, and an Exchange mailbox shared with him, which none of
them has. Decided 2026-10-03 (Q74, "D1 + D2"); the decisions behind checks 6 to 8 are also held by
`T1/ExchangeWritePathTests`.

**Only he runs them.** They write in his real mailbox. An agent performs none of them, never on his behalf
and never "to save time": mailbox-safety rules 1 to 3 apply in full. An agent asks whether it has been done;
that is all.

**What you need:** Outlook closed, a phone or a web mailbox that reads one of your own addresses outside
Outlook, and for checks 6 to 8 a mailbox S that is shared with you (Full Access and Send on Behalf, not an
account of its own) and an address X you may NOT send on behalf of. Keep the installer of the version you
have now: when a check fails, that is the way back. Begin every subject with `[OutlookAI-D2]` and send only
to yourself.

A check that fails holds the release until it is understood. Write down what the pane or the AI said.

## The program

1. **The update** (5 minutes). With Outlook closed, start `OutlookAI-v<version>.exe` from
   `.work\release\v<version>\`, which the dry run of the release made. If Windows asks about an old
   certificate under **Root Certificate Store**, answer Yes. Then open Outlook.
   *See:* **OutlookAI Settings**, the **Settings** button of the **OutlookAI** group on the Home ribbon, shows
   the new version on its **Updates** tab, and your model, prompts, buttons and tuning are as they were. On a
   narrow screen the group stands behind the **...** at the end of the ribbon. The **AI apps** tab says nothing
   of a .NET runtime that is missing: setup has then fetched it from Microsoft, about 40 MB, for the first time
   over a real network (see the end of this page).
   A PC that updates by itself asks nothing: 6 to 8 seconds after Outlook closes a progress window comes, and
   after about 30 seconds it is done (seen on a clean test machine that had 3.1.0.325).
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
     *Why by hand:* the test machines never ask the real Claude, and how Outlook hands out the bytes of an
     attachment was measured on a mailbox without Exchange.
   - Select a mail to yourself in the list and press **Reply** in the reading pane, so that the reply opens there and
     not in a window of its own. Type two sentences and press **Edit current draft**. *See:* the pane stands beside
     that window; the new text stands in the reading pane, above the signature and the quoted mail; Ctrl+Z puts yours
     back. Press **Edit current draft** again, and **Pop Out** while Claude works. *See:* the reply is in a window of its
     own with your text as it was, and the pane there says that the request ended with it. Close it, and answer No when
     Outlook asks to save it.
     *Why by hand:* the Outlook of every test machine opens a reply in a window of its own, whatever was changed on it,
     so no test has seen OutlookAI write in the reading pane.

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
   address> with a bold word and a list in it, and my signature. Then a reply to <a mail you sent yourself>,
   also with my signature." Read both drafts, then: "Send them both."
   *See:* one draft each, also when the call was slow, with a signature that is right on screen. Claude shows
   you the recipients, the subject and the text and asks before it sends. On your phone both mails have the
   bold word and the list, the picture of your signature stands in its place, and there is **no attachment
   `winmail.dat`**.
   *Why by hand:* the test machines have Office LTSC 2024 and 2021, and whether a draft leaves as normal mail
   depends on the Office that made it.

## A mailbox that is shared with you

Ask for each step in plain words; the names of the tools and their answers are there to check it by.

6. **Send on behalf** (6 minutes). A new draft to yourself, sent with `sent_on_behalf_of` = S; then the same
   with X.
   *See:* the first arrives as you on behalf of S, and the answer's `sentOnBehalfOf` is S. For X a
   non-delivery report comes back and nothing is delivered. *Fail:* it is sent AS S, or the mail for X
   arrives, or nothing at all comes back for X while the tool said `sent`.
7. **Reply to a mail in S** (4 minutes), and ask to send that reply.
   *See:* the draft is in the Drafts of S, in its conversation, with quote and signature. `send` refuses with
   `no_sending_account`, with `sent_on_behalf_of` = S too, and gives no `confirm_token`.
8. **Change it, throw it away, archive, and undo** (6 minutes). Have that draft changed (`update_draft`),
   discarded (`discard_draft`) and brought back (`move_mail`). Then have a test mail in S archived
   (`archive_mail`) and brought back.
   *See:* the change is in the draft; the discarded draft is in the Deleted Items the answer names; the
   archived mail is in the Archive of S itself, not in yours, and no new folder appeared; both come back.
9. **Clean up** (4 minutes). Delete the `[OutlookAI-D2]` mails yourself, in Outlook, and ask: "What did you do
   to my mail in the last hour?"
   *See:* the Outbox is empty, nothing with that subject is left in S, and the answer, from OutlookAI's audit
   log, has a line for every draft, send, move and archive above.

## What nobody could try before the release

The update was practised on clean test machines, also with a chat open, a full disk, a busy Outlook and a setup
that is cancelled or ended by force (`Docs/live-tier-on-the-vm.md` section 4.19 has every case). Four things
could not be, and none of them holds the release:

- **Microsoft's download of the .NET runtime over a real network.** The test machines have no network. A stand-in
  for Microsoft gave them the real file, refused it, and stopped half-way. Your own update in check 1 is the first
  real one. If it fails, setup says so, the pane works all the same, and OutlookAI tries again at every start of
  Outlook.
- **A real power cut during an update.** A setup that was ended by force while it wrote its files stands for it:
  Outlook then opened without OutlookAI, and the installer, run again, made it whole. A power cut can also lose
  files that Windows had not written to the disk yet; the way back is the same.
- **A disk that has no room for one more file.** Filling the disk did not bring it about: with 1 MB free by Windows'
  own count setup still wrote its 22 MB, and the download of an update went onto a disk with 20 MB free. What was
  seen is that setup starts nothing with less than 64 MB free, says so, and goes on once there is room. A setup
  that was cancelled while it wrote put back the version that was there.
- **A PC with an ARM64 processor.** There is none here. OutlookAI's mail server and its .NET runtime are made for
  x64 processors, which Windows 11 on ARM imitates; nobody has seen OutlookAI run there.
