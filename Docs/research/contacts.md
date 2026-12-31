# Contacts: what was asked and what was met

Asked for on 2026-12-27 by the chat that cleaned up the maintainer's contacts and had to script all of this itself. He chose plain
tools (questions 271 to 274, `QUESTIONS.md` decision log): the merging and the other judgements below are the calling AI's.

**Reading.** The contacts folders per mailbox with their counts, real ones apart from hidden ones (Recipient Cache, GAL Contacts,
Companies); contacts with all their fields, photo and dates included; doubles inside a book and between books, by normalised number,
address and name; whose number or address this is, over all mailboxes, and when there was last mail with that person; the remembered
addresses apart from real contacts; per mailbox, whether its contacts may be read and changed.

**Writing.** Create, change, merge, move between mailboxes, delete to Deleted Items, set the photo, many at once, with a dry run, a
record of the state before and an undo; contacts to an archive data file and back; a book as one .vcf and as .msg per contact, with
a count, and a .vcf into a chosen mailbox.

**What it met.** Measured by that chat on 2026-12-28, not checked in this repository:

- Outlook for Android shows every contacts folder of a mailbox, after about 8 minutes.
- Saving or moving a contact with a birthday adds a birthday to the calendar each time. (Measured here on 2026-12-31 with data
  files: only a move between two mailboxes does, from the second one on, and only when the birthday was set after the contact was
  first saved; `Docs/live-tier-on-the-vm.md` section 4.25.)
- Outlook rewrites foreign numbers and sometimes the display name of an address, so read back after saving.
- Numbers pasted from a phone can hold invisible characters, so compare ordinal.
- `AddStoreEx` type 3 is the old ANSI format, which loses characters, and 2 is Unicode.
- A .vcf file comes in Windows-1252 or in UTF-8.
- Reading `ItemProperties` per contact is very slow; asking for named fields is fast.
