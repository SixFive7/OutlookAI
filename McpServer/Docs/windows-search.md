# Windows Search and Outlook's search box: what was measured

`search` asks the index of Windows Search and reads the newest mail from Outlook, and answers only when the two together
have as many mails as Outlook. This document has what was measured of Windows Search and of Outlook's own search box,
and which part of the code rests on it. [`McpServer/README.md`](../README.md#search) says what the code does with it.

Measured on the indexed test guest unless another place is named: Windows 11 25H2 (build 26200), Outlook LTSC 2024
(16.0.17932), 181,000 items in the index, mail in data files, system language English, regional format Dutch. "The
workstation" is Windows 11 build 26300 with Outlook LTSC 2021 (16.0.14334).

## Words the index does not have

Windows turns HTML into text for its index with `nlhtml.dll` (2008.0.26100.1), and that reader writes some words
together. What is joined can be found neither by the index nor by Outlook's box, and building the index anew brings
nothing back.

| In the mail | What is missed |
| --- | --- |
| a link, whatever its address ends in but a slash, and no space before its text | the first word of the link's text: it is glued to the address |
| a word right after the text of a link | that word |
| `<div>`, table cells or headings with no white space between them, as Gmail writes | both words at each join |
| a picture in the middle of a line, then a word | that word (read from the reader on the workstation, not searched for) |

`<p>`, `<br>`, `<li>`, a space or a line break in the source keep words apart. Of 21 pieces of HTML, each as a
received mail and as a draft, 11 lost a word both ways, and Outlook's box missed the same mails as the index (12 of
12).

## What Outlook's search box asks

Read from the statements that Outlook sends and Windows Search logs, for 82 queries typed into the box. `SearchWords`
holds the rule, `WsSqlBuilder` writes it down.

- **Typed words**: one `CONTAINS` a word, each with a star, so each word is the beginning of a word. All are required,
  and each may stand in any of 17 named properties (`WsSqlBuilder.SearchedColumns`) and eight without a name.
- **Words in quotes**: one `CONTAINS` with the whole phrase and no star.
- **A word with marks in it** is cut at every character that is not a letter, a digit or an underscore, and each piece
  is asked with a star, or the word whole. An amount (`1.234,56`) is not cut. In quotes the marks become spaces.
- `from:`, `to:`, `subject:` and `attachment:` look in those properties alone. `AND`, `OR` and `NOT` work in capitals
  only.

With marks in the words that rule gave the box's own list for 38 of 42 queries. The other four hold an
operator, which a search refuses, or a hyphen in quotes, which it asks as a space.

**It costs little**: 40 ms for one word and 76 ms for three in a mailbox of 160,000 mails, where
the subject and the text alone took 38 and 57 ms. The group of properties has to be the first thing in the `WHERE`.

**Other forms of a word find nothing.** With an English or a Dutch keyboard Outlook adds `FORMSOF(INFLECTIONAL, ...)`,
and in 24 of 24 cases the list was the same without it: `invoices` does not find `invoice`.

### The language number

The third argument of `CONTAINS` is a language. It decides how Windows cuts the words that are asked, and so which
mails it finds.

- **Outlook sends the language of the keyboard**, so the same words typed on two PCs can give two lists. The box
  misses mails that hold exactly what was typed (`1.234,56`, `v1.2.3`, a telephone number).
- **Without a number** Windows takes the user's regional format: then `3.5` finds the mail with `3,5` and not the one
  with `3.5`.
- **The system's language** is the only one of seven numbers that found every mail that names no language.
- **Windows cuts each mail in that mail's own language**: that of `lang` in its HTML, else that of its text once there
  are some sentences of it. The header `Content-Language` does nothing.

| Asked for, with a star | An English mail, or none told | A German mail | A Dutch mail |
| --- | --- | --- | --- |
| `1.234,56`, `2,75` | 1033 only | any but 1033 | any but 1033 |
| `v1.2.3` | 1033 only | 0 or 1031 | 1043 or no number |
| `3.5` | 0, 1033, 1031 | 0, 1033, 1031 | 1043 or no number |
| `28.12.2026` | any | any | any |

So no number finds them all, and a word with a digit or a mark is asked in several (`WsSqlBuilder.LanguagesOf`). A
third number costs nothing that can be measured.

**An apostrophe** cuts a word in a German, a French and an Italian mail, straight or curly, and not in an English or a
Dutch one: `école` finds `l'école` in the first three alone. `O'Brien*` finds the name in an English mail with 1033
and with the apostrophe the mail has, and in a German one with 0 and with either.

## How Windows Search reports its state

`LiveWindowsSearch` and `CrawlScope` ask it, `WindowsSearchWatch` and `SearchCheck` judge the answers. An ordinary
program may ask all of this.

- **IDLE with nothing waiting does not say that the index is complete.** Outlook tells Windows Search of a change some
  time after making it, and until then Windows knows of nothing to do. The two sides agreed after this long (20
  rounds, all of them in the end):

  | What changed | One mail | 20 mails at once |
  | --- | --- | --- |
  | came in | 5.3 to 16.8 s | 5.4 to 16.0 s |
  | moved to another folder | 0.9 to 8.3 s | 5.3 to 8.5 s |
  | deleted, into Deleted Items | 4.4 to 11.6 s | 2.7 to 7.7 s |
  | deleted for good | 4.9 to 9.7 s | 4.2 to 7.8 s |

  `DifferenceWatch.AnnouncementTime`, 40 s, is twice the longest and a little more.
- **`URLBeingIndexed` is no sign of work**: it gave an address in 12 of 12 readings of an idle index.
  `GetURLIndexingState` is not implemented (`0x80004001`), so Windows does not say whether it has one mail.
- **Asking the catalog starts a stopped service** within a second. So ask first whether `SearchIndexer.exe` runs. A
  question in SQL starts nothing, and answers `0x80041820`.
- **The service cannot be paused**, and an ordinary program may not stop or start it (error 5). Only the catalog
  reports a pause, with its reason. Windows starts a service that crashed again by itself, after 30 seconds.
- **How long is stuck.** With the process that reads mail for it frozen, and every new one too, nothing moved for 389
  s at the longest, and then it went on. So `WindowsSearchWatch.StuckAfter` is 8 minutes.
- **Counting the mails of every folder** (`GROUP ON ... AGGREGATE COUNT()`): `System.Data.OleDb` cannot read the
  answer, 80 of 80 times. ADODB with its cursor on the server's side can, in 78 to 102 ms for 180,418 mails in 24
  folders. One row a mail, counted here, took 10 to 24 s.
- With 500 MB left on the disk new mail was still taken in. Less room was not tried.

### Mail that Windows Search leaves out

**When a process with which it reads mail crashes or hangs, Windows Search leaves that mail out, says it is done, and
does not come back to it**: none of 9 came in by itself in 75 seconds, and one was still missing after 76 minutes. A
power cut, a stop of the service and an Outlook that is closed in the middle left nothing out.

- **A mail that is missing altogether** shows in the folder's count. Asked for by its own address
  (`ReindexMatchingURLs`) it comes in: 16 of 16 in 1 to 4 s. One that is there and lacks some of its words comes back
  whole (6 of 6), after 64 s in one case, which is where the 130 s of `MailsReadAgain.Time` come from. Moving it helps
  too (5 of 5). Asking for its whole folder does not (0 of 2), nor does telling the indexer that it changed (0 of 3).
- **The address of a missing mail can be made**: that of a mail beside it up to the last slash, then its own id as the
  index writes one.
- **An attachment can be there without its words**, or with the first part of them, while every count is equal. That
  happened in 4 of the 6 rounds in which a process was made to crash or hang. Nothing that can be asked cheaply tells
  it, so a search cannot either. An entry without any word can be asked for (`NOT CONTAINS` over every letter and
  digit, 2.0 s over all mail), and some attachments rightly have none.

### An index that is built anew, and a mailbox that is left out

- **A rebuild never says it is done while it works** (22 minutes watched), and it lists every mail before it reads
  many: after 22 minutes one mailbox had 277 mails in the index and three had none.
- **Outlook may have to be started again after a rebuild.** With the same Outlook running on, mailboxes stayed empty
  for 35 minutes with Windows Search idle, and were whole 27 to 36 s after Outlook was started again. Which mailbox
  stays empty, and why, is not known. One start was not always enough when Outlook had only just been started.
- **After that a small mailbox can wait for hours behind a large one**: 160,000 mails came in at 9.6 a second. That is
  where `MailsReadAgain.MostOtherWork` comes from.
- **A mailbox that was left out of Windows Search stays empty when it is taken in again.** Outlook tells of a mail
  once. Nothing brought it back but a rebuild: not its address, not the address of each of its mails, not all mail of
  the user read again (`ReindexSearchRoot`), not a new start of Outlook.
- An ordinary program may throw the index away (`ISearchCatalogManager::Reset`). OutlookAI never does.

## Entries of mail that is gone

- **Deleting mail leaves nothing behind**, also with the service stopped or its process ended at that moment (60
  mails, both folders compared address by address).
- **Leaving a mailbox out takes its entries out**: 20,048 in 4.2 minutes. A restart of the service in between loses
  that work, and the entries stay for good.
- After a reset a store that no open profile holds keeps its own row and nothing below it.
- Windows answers no question about one address, and the count of a folder gives only the difference of one entry too
  many and one mail missing. So a folder whose counts differ is compared mail by mail (`FolderLooker`,
  `MissingMails`).

## What was not measured

- Languages other than English, Dutch, German, French and Italian, and a PC whose system language is not English. A
  Chinese, Japanese or Thai word is asked in the numbers of those languages too (2052, 1028, 1041, 1054), because
  Windows cuts a run of such letters; which of them a mail needs is not known.
- The words and the repairs with an Exchange or IMAP mailbox.
- How long a mail takes that is asked for while the index has much other work.
- A mail that Windows cannot read at all: none could be made.
