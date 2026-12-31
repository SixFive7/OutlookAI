# Question 260: what the new search rests on, measured

Four questions about Windows Search and Outlook's own search box, for the search that either answers correctly or refuses
(question 260, option (e)). Every statement below says where it was measured; what was not measured is named in its section.

- **"The guest"** is the indexed test guest, from its frozen checkpoint: a clean Windows 11 25H2 (build 26200.8037) with
  Outlook 16.0.17932, `nlhtml.dll` 2008.0.26100.1 and 181,013 items in the index. The mails were made there by the test
  itself, handed to the guest's own loopback mail server and fetched by Outlook over POP3, or saved as drafts.
- **"This workstation"** is Windows 11 build 26300 with Outlook 16.0.14334. What ran there was read only: two scripts in this
  folder, which read HTML files they wrote themselves and ask Windows Search about its own state.

## 1. Glued words: the fault is in Windows' own HTML reader

**Measured on this workstation, outside the index and without Outlook** (`Read-HtmlFilter.ps1`, output in
`html-reader.txt`). Windows turns HTML into text for its index through `nlhtml.dll`, version 2008.0.26100.1, which is
registered for `.html`, signed by Microsoft and marked as a file of Windows. It hands over pieces, each with a mark that
says how it is separated from the piece before. For these fragments it says "not separated" (`CHUNK_NO_BREAK`, 0) or writes
the words together itself:

| In the mail | What the reader hands over | Glued |
| --- | --- | --- |
| a link, whatever its address ends in (letter, digit, slash, bare host, query, `mailto:`) | the address, then the link's text marked "not separated" | first word of the link's text, to the address |
| the same with a space or a non-breaking space before the text | the space is kept in front of the word | no |
| an image in the middle of a line, embedded or not, then a word | the image's address, then the word marked "not separated" | the word, to the image's address |
| an image at the start of a paragraph, then a word | the word marked as a new paragraph | no |
| an image, then a space, then a word | the space is kept in front of the word | no |
| `<div>` after `<div>` with nothing between | `firstwordonewordtwo`, one piece | every word at the join |
| `<h1>` or `<h2>` against text with nothing between | `firstwordonewordtwo`, one piece | every word at the join |
| table cells with nothing between | one piece a cell, marked "not separated" | every word at the join |
| Gmail's shape, `<div>a</div><div>b</div>` | `ab`, one piece; an empty line's `<br>` separates | every word at the join |
| `<div>`, headings or cells with a line break in the source between them | white space between the words | no |
| `<p>` after `<p>`, `<br>`, `<li>` with nothing between | separated | no |

**Measured on the guest** (`guest-q1-glued-words.txt`, run 20261226-061356): a clean PC has the fault. 21 fragments, each once
as a received mail and once as a draft: **22 of the 42 mails lost a word, the same 11 fragments both ways.** Outlook's own box
was asked for the first word of 12 of the received mails and missed exactly the mails the index missed, 12 of 12.

| In the mail | First word | Second word |
| --- | --- | --- |
| a link whose address ends in a letter, a digit, `.html`, a query, a bare host, or is a `mailto:` | missed | found |
| a link whose text stands in a `<span>`; a word right after a link's text | missed | found |
| `<div>`, table cells, or headings with no white space between | missed | missed |
| a link whose address ends in a slash; a link with a space before its text | found | found |
| an image at the start of a paragraph, then a word, with or without alternative text | found | found |
| `<p>`, `<br>`, `<li>` with no white space between | found | found |

The index's own text of each mail shows the join (`https://example.com/abcqrabwordone`), and each missed first word is found under its
glued form. A slash is no loss because the index cuts words there. So a search that asks the index what Outlook's box asks
misses these words as the box does, and a rebuild brings none of them back.

## 2. What Outlook's search box asks

**Measured on the guest** (`guest-q2-search-box.txt`, run 20261226-063727): 30 mails that each hold the word in one place, 32
queries typed into the box in one folder, the list it showed against conditions in the index's SQL, and Outlook's own
statements as Windows Search logged them. 27 of the 32 queries have a condition to compare; the other five use `OR`, `NOT` or a
field such as `from:`.

| The condition, for 27 queries | the same list | more than the box | misses mail the box shows |
| --- | --- | --- | --- |
| **today's: subject or text, whole words** | 9 | 1 | **17** |
| subject or text, word beginnings | 7 | 3 | 17 (one of them also gives more) |
| every property, whole words | 12 | 1 | 14 |
| **every property, word beginnings** | **21** | 4 | 2 |

Today's condition misses a mail for two reasons: the word stands in a sender, a recipient or another field it does not look in,
or the mail holds a longer word that begins with the one typed.

**The statement Outlook sends** for words typed into the box, word for word but for the seven properties without a name, which
are for sharing and voice mail:

    WHERE WITH (System.Subject, System.Message.FromName, System.Message.FromAddress, System.Message.SenderName,
        System.Message.SenderAddress, System.Message.BccName, System.Message.CcName, System.Message.ToName,
        System.Message.AttachmentContents, System.Message.ToAddress, System.Message.CcAddress, System.Message.BccAddress,
        System.Search.Contents, <attachment extension, MAPI property 0x3703>, System.Message.AttachmentNames, System.Keywords,
        System.Calendar.Location, System.Message.ToDoTitle, ...) AS #G0
      (Directory='<the folder>')
      AND (CONTAINS(#G0, '"walnut*"', 8192) AND CONTAINS(#G0, '"zebrafinch*"', 8192))
      AND NOT (CONTAINS(<MAPI property 0x0EAA>, '"NNOLKNotInCurrentFolder"', 1033))

- **Typed words:** one `CONTAINS` a word, each with a star, all of them required, each in any of the properties.
- **Words in quotes:** one `CONTAINS` with the whole phrase and **no star**. That is three of the four queries where "every
  property, word beginnings" gave more: with whole words all three gave the box's list.
- **`from:`** is the same over the sender's four properties alone, `to:` over the recipient's name and address, `subject:`
  over the subject, `attachment:` over the attachment's names, extension and text.

**Words with marks in them**, which is where the two misses came from (`guest-q5-marks-and-cost.txt`, run 20261228-003608):
another 50 queries, with Outlook's statement read for each. `CONTAINS(..., '"zebrafinch.txt*"')` is the query that misses. Outlook
asks for the pieces:

| Typed | Outlook asks, each over the group above |
| --- | --- |
| `zebrafinch.txt` | (`"txt*"` AND `"zebrafinch*"`) OR `"zebrafinch.txt*"` |
| `zebrafinch@example.com` | `"zebrafinch*"` AND `"example*"` AND `"com*"`, or the address whole |
| `"zebra-finch"`, in quotes | `"zebra finch"` OR `"zebra-finch"`, no star |
| `28-12-2026` | the three numbers, each with a star, or the date whole |
| `1.234,56` | the amount whole, uncut; other keyboard, other answer: see below |
| `zebrafinch_part` | whole: an underscore does not cut |
| `-walnut`, `NOT walnut` | the word shut out; `AND` and `OR` work in capitals only, in small letters they are words |

The rule that follows: cut an unquoted word at every character that is not a letter, a digit or an underscore, ask each piece with a
star, all required; in quotes, turn those characters into spaces and ask one phrase without a star. 42 of the 50 queries
of that run compare the rule with the box, over the 17 properties below: **38 gave the box's list.** The other four are the operators
`-walnut`, `AND` and `OR`, which the rule does not know, and `"zebra-finch"`, which it still sent with its hyphen: 23 mails too many,
where Outlook's phrase with the space gave the box's list. Over every property (`CONTAINS(*, ...)`) two more differ, with mails too many:
`zebrafinch#1` and `zebrafinch not walnut`.

**The language number**, the third argument of `CONTAINS` (`guest-q8-language-numbers.txt`, run 20261228-080306): 64 mails, 51 queries in the
box, and each condition asked with no number, 0, 1033, 1043, 1031, 8192 and 127. The guest's user format is nl-NL (1043), its system language
1033, its keyboard en-NL (8192). The number decides how Windows cuts the words that are asked, and so which mails it finds.

- **Outlook sends the language of its window's keyboard**: 8192 as the guest stands, 1033, 1043 and 1031 after the keyboard was switched to
  English, Dutch and German. The same words typed on two PCs can so give two lists.
- **No number is 1043, the user's regional format**: the same list in 188 of 188 conditions. It is not the keyboard's and not the system's.
- 0, 1031, 8192 and 127 gave one and the same list in 188 of 188.
- **1033, the system's language, is the only number that finds every one of these mails.** They name no language and hold too little text to
  tell one from, and are cut in 1033.

What the rule finds, "the pieces, or the word in one piece", against the box as the guest stands (8192):

| Typed | the box | no number, or 1043 | 1033 |
| --- | --- | --- | --- |
| `1.234,56` | nothing | nothing | the mail |
| `v1.2.3` | nothing | nothing | the mail |
| `3.5` | the mail with 3.5 | the mail with 3,5 and not the one with 3.5 | the mail with 3.5 |
| `3,5` | nothing | the mail with 3.5 | the mail with 3,5 |
| `192.0.2.10`, `+31 20 1234567`, `020.123.4567`, `€50`, `50` | nothing | the mail | the mail |
| `12:30` | the mail with 12 and 30 apart | that one and the mail with 12:30 | the same two |
| `O'Brien`, `O’Brien` | nothing | the mails with the name | the mails with the name |
| `28.12.2026` | the mail written so | that one, 28-12-2026 and 28/12/2026 | the same three |
| `zebra-finch` | 2 mails | 26, those with `zebrafinch` too | 26 |

- **So Outlook's box misses mails that hold exactly what was typed**, eleven of those tried, and which ones depends on the keyboard. With 1033 the rule missed none that the box showed, but for `body:`, a field it does not know.
- **The word in one piece adds mails** the pieces miss with no number, 1033 and 1043 (`12:30`, both spellings of `O'Brien`, and `v1.2.3` with
  1033), never with 0, 1031, 8192 or 127. It is also what brings the 26 for `zebra-finch`. Outlook's box shows the same 26 with an
  English or a Dutch keyboard.
- **Amounts stay whole.** `1.234,56` cut into 1, 234 and 56 was found with none of the seven. With an English keyboard Outlook asks for
  `1.234*` AND `56*`, or the whole, and finds the mail; with a Dutch or a German one it finds nothing.
- **Dates**: cut into three numbers, `28.12.2026` also finds 2026-12-28 and the numbers standing apart: six mails, the same six Outlook shows
  with an English or a Dutch keyboard. With a German one, or as the guest stands, it shows one.
- Typographic quotes (`“annual report”`) are quotes to the box. `"annual rep*"` is asked as `"annual rep"` or `"annual rep*"`. `C#` asks for
  `C*`. An emoji alone shows nothing, and its statement ends with `0x80041605`; `⚠️ Server down` finds the mail.
  `Hauptstrasse` finds `Hauptstraße`. `|` is no operator. `importance:high` asks `System.Importance >= 5`.

**The language a mail is cut in** (`guest-ql-mail-language.txt`, run 20261228-152148): one line, `1.234,56 and v1.2.3 and 28.12.2026 and 3.5 and
2,75`, in 19 mails that differ in what could say their language. Windows decides it mail by mail:

- `lang` in the HTML decides, on `<html>`, `<body>` or a `<span>`. Without it the language the text is written in does, once there are some
  sentences of it. How much text that takes is not measured.
- The `Content-Language` header does nothing, and neither does the locale a draft carries (MAPI property 0x3FF1).
- A mail with neither is cut in English, which is also the guest's system language: which of the two counts is not told apart.

| Asked for, with a star | English mail, or no language | German mail | Dutch mail |
| --- | --- | --- | --- |
| `1.234,56`, `2,75` | 1033 only | any but 1033 | any but 1033 |
| `v1.2.3` | 1033 only | 0 or 1031 | 1043 or no number |
| `3.5` | 0, 1033, 1031 | 0, 1033, 1031 | 1043 or no number |
| `28.12.2026` | any | any | any |

**No single number finds them all.** 1033 and "no number" together miss one case of the 15, `v1.2.3` in a German mail; with 0 as a third they
find every one. That is measured for a user whose format is Dutch and for these three languages. The third number costs nothing that can be
measured (`guest-qm-missing-mails.txt`): the middle of the repeats was 251 to 283 ms for `3.5*` with two numbers and 224 to 285 ms with three, 21 to
25 ms and 20 to 25 ms for `1.234,56*`, over the mailbox of 160,000 mails and over all mail.

**An apostrophe** (`guest-qa-apostrophes.txt`, run 20261229-034024): `l'école`, `l’hôpital`, `geht's`, `gibt’s`, `O'Brien` and `O’Connor` in mails of five
languages, told once by `lang` and once by sentences around them, which made no difference, and in one mail without a language.

- **In a German, a French and an Italian mail a word begins after an apostrophe**, straight or curly: `école*`, `brien*` and `connor*` find it with every
  number. In an English mail, a Dutch one and the one without a language no word begins there.

| Asked for | English, Dutch, no language | German, French, Italian |
| --- | --- | --- |
| `O'Brien*` with 1033, 1043 or no number | found, when the mail has the same apostrophe | not found |
| `O'Brien*` or `O’Brien*` with 0, 1031 or 1036 | not found | found, whichever apostrophe the mail has |
| `O Brien*`, a space for the apostrophe, any number | not found | found |

- **So a name with an apostrophe needs three questions**: both spellings with 1033, and the pieces, or a spelling with 0. The one exception is `'s`:
  `gibt's*` with a straight apostrophe found the curly `gibt’s` in those mails too.
- **`O'Brien` as whole words does not find a mail that holds only `O'Brien's`** in an English or a Dutch mail; with a star it does. In a German, a French
  or an Italian mail it does without one.

**Other forms of a word** (`guest-qf-word-forms.txt`, the same run). With an English or a Dutch keyboard Outlook adds
`FORMSOF(INFLECTIONAL,"word")` to words outside quotes, and **it finds nothing by it**: twelve mails, each with one of invoice, invoices, mouse,
mice, send, sent, factuur, facturen, huis, huizen, betalen and betaalt, each word asked with both keyboards. `invoices` does not find `invoice`,
`mice` not `mouse`, `huizen` not `huis`. In all 24 cases the box, the word's beginning, and the beginning or `FORMSOF` gave one list, with
no number, 1033 and 1043. It costs nothing that can be measured: 115 to 157 ms for `invoice` in the mailbox of 160,000 mails, with and without.

The clause, as our own client sends it and Windows Search accepts it. The group has to stand first in the `WHERE`:

    WHERE WITH (System.Subject, System.Message.FromName, System.Message.FromAddress, System.Message.SenderName,
        System.Message.SenderAddress, System.Message.BccName, System.Message.CcName, System.Message.ToName,
        System.Message.AttachmentContents, System.Message.ToAddress, System.Message.CcAddress, System.Message.BccAddress,
        System.Search.Contents, System.Message.AttachmentNames, System.Keywords, System.Calendar.Location,
        System.Message.ToDoTitle) AS #G0
      SCOPE='<the mailbox>' AND CONTAINS(#G0, '"zebrafinch*"') AND CONTAINS(#G0, '"txt*"')

**What it costs**, on the guest's mailbox of 160,000 mails, the newest 26, middle of the later rounds in milliseconds:

| Typed | today's condition | the clause above | every property |
| --- | --- | --- | --- |
| one word, `invoice` | 38 | 40 | 39 |
| two words | 49 | 50 | 62 |
| three words | 57 | 76 | 73 |
| three letters, `inv` | 48 | 38 | 70 |
| one letter, `i` | 26 | 52 | 150 |
| a number | 32 | 62 | 82 |
| a file name, not there | 22 | 9 | 8 |

The first round took at most 92 ms with the clause above, and at most 138 ms with today's.

## 3. How Windows Search reports its state

**Measured on this workstation, not elevated, while idle** (`Read-SearchState.ps1`, output in `search-state-idle.txt`):

- `GetCatalogStatus`, `NumberOfItemsToIndex` and `NumberOfItems` answer an ordinary program. All readings together took
  3 to 1,783 ms on a host that was 99 % busy.
- **`URLBeingIndexed` is no sign of work.** With the status IDLE and all three queues at 0 it gave a `mapi16:` address in every
  one of the 12 readings. Do not read an address there as "busy".
- **`GetURLIndexingState` is not implemented** (`0x80004001`). Windows will not say whether one mail is indexed, failed or gone.
- **The service cannot be paused** (`CanPauseAndContinue` false). Only the catalog can report PAUSED, with a reason.
- **An ordinary program may not stop, start or pause the service** (error 5 for each right). A repair that restarts it needs
  administrator rights. Windows restarts a service process that crashed by itself after 30 seconds.
- `get_ConnectTimeout` and `get_DataTimeout` answer 0. The registry (`HKLM\SOFTWARE\Microsoft\Windows Search\Gathering
  Manager`) holds the values: 20 s to the first piece of an item, 20 s from piece to piece, 120 s for the filter process,
  4 retries, 120 s apart. Windows pauses indexing under 1,024 MB of free disk and under 64 MB of free memory.

**Counting the index's mails a folder, measured on the guest** (`guest-q6-counts.txt`, run 20261228-003608). The answer to
`GROUP ON ... AGGREGATE COUNT()` holds a column that is itself a set of rows. What reads it decides everything:

| How it is read | Result | 24 folders, 180,418 mails |
| --- | --- | --- |
| ADODB with its usual cursor on the server's side | right, 20 of 20 | 78 to 102 ms |
| one row a mail, counted in our own code | right, 20 of 20 | 10 to 24 s, the first time 87 s |
| ADODB with a cursor on the client's side | `0x800A0CB3`, every time | - |
| System.Data.OleDb, in four ways | fails every time, 80 of 80: `0x80040E25`, or a null reference inside `RowBinding.FreeChapter` | - |

`System.Data.OleDb` cannot read this statement at all. That is why every count of the first night failed.

A second run counted the same 24 folders 100 times more, right each time: the first in 159 ms, the middle one 165, the slowest 349. One row a
mail ran into its limit of 120 s there (`0x80041607`).

**How long the counts differ after a change, measured on the guest** (`guest-q6-counts.txt`, 4 rounds, and `guest-q6-waits.txt`, run
20261228-080306, 16 rounds; every one of the 20 agreed in the end):

| What changed | One mail, 15 rounds | 20 mails at once, 5 rounds |
| --- | --- | --- |
| arrives | 5.3 to **16.8 s** | 5.4 to 16.0 s |
| moved to another folder | 0.9 to 8.3 s | 5.3 to 8.5 s |
| deleted, into Deleted Items | 4.4 to 11.6 s | 2.7 to 7.7 s |
| deleted for good | 4.9 to 9.7 s | 4.2 to 7.8 s |

300 mails at once (first night, by the queue and the row count) took 23 s after the first and 8 s after the last.

**For nearly all of that time Windows says IDLE with nothing waiting**: 61 of 67 readings after the first mail, 15.5 s on end, and
the first 17 of the 23 s for the 300 mails. Windows knows of nothing to do until Outlook hands the change over. The work itself is
short: 300 mails were read in 5 s, and one mail with 13.6 million characters of text attached in 10 s.

**How long is stuck, measured on the guest** (`guest-q7-frozen-readers.txt`, run 20261228-080306). One mail with a text attachment of 400,000
words and five ordinary mails behind it, while a process of Windows Search stood frozen, as one that hangs would:

| Frozen | Longest time nothing moved | What happened |
| --- | --- | --- |
| the reader of texts (`SearchFilterHost`), once | 135 s | Windows ended it after 227 s; the queue was empty after 252 s |
| every new reader of texts | 135 s | ended after 418 s; the queue was empty after 289 s |
| the fetcher of mails (`SearchProtocolHost`), once | 179 s | Windows went on without it; the queue was empty after 220 s |
| every new fetcher of mails | **389 s** | another every 195 s, and the queue one shorter each time; done 21 s after they were let go |

So an index in which neither the queue nor the number of entries moved for **8 minutes** is stuck: longer than anything seen, and twice what one bad
mail does. What counts is that nothing moves, not how long it takes.

**A full disk** (`guest-qd-full-disk.txt`, run 20261228-152148): with 500 MB left on C: five new mails were in the index after 18.4 s, and the
status was never anything but IDLE or PROCESSING_NOTIFICATIONS. The 1,024 MB of the registry did not stop it. Less room was not tried.

**A reader that hangs leaves things out for good, and Windows says it is done**, in the same run:

- **A mail can stay out of the index.** One was missing after the first freeze, another after the frozen fetcher, two more after the last. With
  IDLE and nothing waiting the first was still missing 76 minutes later, at the end of the test. The counts show it. Which mail it was is not recorded.
- **An attachment can be in the index without its words.** After both freezes of the reader of texts the attachment had its entry and a word from
  its very start gave no hit.

**What is left out, mail by mail, measured on the guest** (`guest-q9-left-out.txt`, run 20261228-150328). Twelve rounds of six mails, each with a
text attachment, one of 13.6 million characters; every mail looked up by its id before and after, and Windows given 40 s of IDLE to finish:

| What happened | Rounds | Left out for good | Counts of mails |
| --- | --- | --- | --- |
| nothing | 1 | nothing | equal |
| the reader of texts crashes | 2 | the last part of the long attachment; the last part of another and all words of two short ones | **equal, both times** |
| the fetcher of mails crashes | 2 | one mail; one attachment | 42 against 41; **equal** |
| the power goes: the indexer and both helpers end | 2 | nothing | equal |
| the service is stopped, as at a shutdown | 2 | nothing | equal |
| Outlook is closed as soon as the mails are in | 1 | nothing | equal |
| the reader of texts hangs, ended by Windows after 409 s | 1 | three mails and four attachments when the watch ended at 421 s, with 4 still waiting | 87 against 84 |
| the fetcher of mails hangs, let go after 255 s | 1 | one attachment | **equal** |

**So a mailbox can hold every mail in the index, with equal counts and Windows IDLE, and still miss an attachment or its words**: four rounds of
the twelve ended so. One crash of Windows' own reader is enough. How often it crashes in daily use these rounds cannot say, because they
made it crash. The event log of one PC in daily use held no crash and no hang of either process in the nine days it went back (19 to 28 December
2026).

**What gives it away:**

- **Windows names a mail it skipped.** The indexer's own log (`GatherLogs\SystemIndex\*.gthr`) has a line with the address of the mail that was missing
  altogether and the code `0x80040DB4`, "The filtering process has been terminated", from the second of the crash. The attachments without
  words are not named there. **An ordinary program may read it**, without administrator rights: in the round on missing mails (below) it named all 20
  damaged mails, and said rightly of each whether the mail, its attachment or both were missing. Whether it also names mails that are whole was
  not looked at.
- **No property of the entry does.** 1,689 properties are known to Windows. 1,074 of them the index does not give, 570 were empty, and in
  none of the others does an attachment without words differ from a whole one in a way that names a fault. `System.Search.AutoSummary` is
  not empty: it holds the name.
- **An attachment without any word can be asked for**: `NOT CONTAINS(System.Search.Contents, '"a*" OR "b*" ... OR "9*"')`, no word that begins with a
  letter or a digit. Over all mail it gave 10 attachments in 2.0 s, both damaged ones among them, and some that rightly have no such word.
- **Nothing found shows a text that was cut off part-way.**

**What brings it back**, each tried for 75 s on what was left out. The first row and one of the moves are from the round on missing mails:

| | Whole again | After |
| --- | --- | --- |
| **a mail that is missing altogether: the address it would have, read again**: `ReindexMatchingURLs(<address>*)`, no administrator rights | **16 of 16** | 1.2 to 4.0 s |
| a mail that is there but lacks something, its own address read again | 6 of 6 | 1.2 to 4.0 s; 64 s once, for the last words of a long attachment |
| the mail moved to another folder | 5 of 5 | 4.7 to 58 s |
| Outlook closed and started again | 1 of 1 | 50 s |
| the service restarted, which needs administrator rights | 1 of 2 | 36 s |
| the whole folder read again, by the same call | 0 of 2 | - |
| the indexer told that the mail changed (`OnItemsChanged`, which answers 0) | 0 of 3 | - |

All mail of the user read again (`ReindexSearchRoot`) brought back 2 of 4 while the indexer was still at work on them, which proves nothing.

**A mail that is missing altogether** (`guest-qm-missing-mails.txt`, run 20261229-034024): three rounds of 12 mails, in each of which the fetcher of mails was
ended twelve times. 17 mails were missing altogether and three more had lost their attachment.

- **Nothing comes back by itself**: 0 of the 9 that were left alone for 75 s while the others were asked for. Asked for or moved after that, all 9 did.
- **The address can be made from the mail's id**: the address of a mail beside it up to the last slash, then the id written as the index writes it, zeros
  in front. All 16 that were asked for so came back. The run meant to try two ways of writing the first four bytes, 8 mails each, `EF 00 00 00` as in
  Microsoft's example and the zeros of the id itself. But it took the first from a mail beside, and the index of this guest has zeros there (read in run
  20261229-182453), so both ways gave the same address. What an address with `EF` in front does there is not measured.
- **The call takes 1 to 10 ms**, opening the catalog included. 36 addresses one after another took 41 ms, and none of the 36 mails left the index while they
  were read again.
- **The counts showed every missing mail**, 6, 6 and 5, and none of the three missing attachments.
- The moved one was in the index at its new place after 4.7 s, and back in the Inbox after 6.5 s, with its words and with both folders' counts right.
- Not measured: how long it takes while the index is busy with other mail, and whether a mail that is not back after 75 s comes later, because
  every one was back by then.

**An index built again, measured on the guest** (`guest-qr-built-again.txt`, run 20261228-151601), watched for the first 22 minutes of a rebuild of
181,000 entries:

- **An ordinary program may throw the index away**: `ISearchCatalogManager::Reset` needed no administrator rights.
- **Windows never said that it was done**: not IDLE in any of 393 readings, `FULL_CRAWL` in all that were written down, and nothing stood still for
  longer than 13.8 s. So a rebuild at work is taken neither for a finished index nor for a stuck one.
- **It lists before it reads.** The queue grew by some 120 mails a second, to 156,424 after 21.8 minutes, while only 277 mails were in the index, all of
  one mailbox. The other three held none, a mailbox of 68 items among them: after a rebuild every mailbox is without its mail for longer than this.
- The end of the rebuild was not reached, so whether Windows says it is done too early at the very end is not measured.

**A rebuild needs a new start of Outlook, measured on the guest** (`guest-qr-restart-of-outlook.txt`, run 20261229-182453, commit `d7433c8b`). The index was
thrown away three times, and how many mails it held of each mailbox was read every few seconds:

| | With the same Outlook | After Outlook was closed and started again |
| --- | --- | --- |
| the mailbox of 68 mails had been left out before and taken in again, and the largest was left out | nothing of any mailbox for 10 minutes, idle from the first minute on | 68, 342 and 8: whole 28 s after Outlook's window was up |
| the largest left out | 8 and 342 whole after 88 and 134 s, the 68 not one for 10 minutes, idle from about the second minute on | whole after 27 s |
| every mailbox in the index | 8 and 342 whole after 87 and 261 s; of the 68 and of the 160,000 not one for 35 minutes, idle all the time | the 160,000 were listed within 13 minutes and then came in at 9.6 a second, so in some 4.6 hours; of the 68 not one in the 24 minutes until the end |

- **So Windows says that it is done while the index lacks whole mailboxes**, the case the two counts are for. Which mailbox stays empty did not go by
  whether it was left out before. Why is not known.
- **After the new start a small mailbox can wait for hours behind a large one**, and Windows Search is not done then.
- The refusal in the last case was wrong for that time: it called the 41 mails of the folders searched unreadable and offered to move them, because they had been
  asked for before the restart and more than 20 minutes were over. With more than 11,500 others waiting no mail's time runs now, and a mailbox of
  which the index holds nothing is called missing. `T1/ReadAgainTests` holds that with the numbers of this run; it was not run on a guest again.
- **The new start can come right after the rebuild** (run 20261229-195430, commit `0ed32bfa`, twice, the largest left out): Outlook was closed some 5 to 20 s
  after the index was thrown away, and all three mailboxes were whole 34 and 35 s after its window was up. A rebuild with Outlook closed was not tried.
- **An Outlook that has only just started needs a second start one time and not the other** (the largest left out, once each). Thrown away 35 s after
  Outlook's window was up, the index had all three whole 36 s later, and the search asked in between waited inside its call and gave every hit (run
  20261229-234313, commit `c7703f9c`). Thrown away 42 s after it, the index held the 8 and nothing of the other two after 43 s, and the search was refused;
  after one more start all three were whole 29 s after the window was up (run 20261230-004024, commit `328a0c9e`). So the refusal names the start always.

**A mail that is read again, by the product itself** (same run). Of 12 new mails the fetcher passed over 6. Searches answered meanwhile, and named them; 40 s
after they were missing the product asked for them, and 12 of 12 were in the index a second after the answer that said so. A mail Windows Search
was told was deleted did not come back when it was asked for: it was called unreadable after 172 s, moved aside after a yes, and read at its new
place 12 s later.

**A mail that Windows cannot read could not be made.** Broken text (`0x1009`, `0x1013`) is refused by Outlook, and a broken list of reply addresses
(`0x004F0102`), written into a draft of the test, crashed Outlook 16.0.17932. That attempt is no longer in the harness.

**The service, measured on the guest** (run 20261226-063727):

- **Asking the catalog starts a stopped service**, within a second: `RECOVERING` with 536 waiting, then `IDLE`. Ask the service
  manager first, or the check itself changes what it checks. Asking the index in SQL starts nothing in 8 s and gives `0x80041820`.
- A pause is refused (error 1052). An ordinary program may not stop the service (error 5).
- Five mails that arrived while the service was stopped were in the index as soon as it ran again.

**Measured before, on the indexed guest** (`Docs/live-tier-on-the-vm.md`, the Q69 block of section 2.4, and section 8 items 22
and 24):

- 19,800 mails were queued in the first minute of an Outlook start and indexed 7.6 to 9.6 minutes after it.
- After a reset, a store no open profile holds keeps only its own row and nothing below it. It is empty and Windows says IDLE.
- `Store.IsInstantSearchEnabled` read False for a store whose mails were being indexed: no evidence either way.

**What that lets the check conclude, and what it does not:**

| Reading | What it means | How sure |
| --- | --- | --- |
| counts equal | answer | the counts decide, not the status. One leftover and one missing mail cancel out (section 4), and an attachment without its words does not show |
| counts differ, IDLE, queues 0, for less than about 20 s | a change Outlook has not handed over yet | measured, the longest was 16.8 s. IDLE alone proves nothing |
| counts differ, IDLE, queues 0, for longer than that | Windows considers itself done | skipped when a process of Windows Search crashed or hung, unreadable, left over, or out of scope |
| counts differ, queue above 0 or status not IDLE | busy, or stuck | cannot be told apart in one reading. The stuck index of 23 December read PROCESSING_NOTIFICATIONS with a growing queue, as a working one does. Falling queue or rising count means busy; nothing moved for 8 minutes means stuck |
| the service is not running | stopped | certain, by the service manager, before the index is asked |
| `IncludedInCrawlScopeEx` says no for the mailbox | left out of the index | certain, at once, and it needs no rights |

**Windows' question for administrator rights closes by itself** (the same run, `R4b`): left unanswered it stood for 123 s, on a screen of its own, and Windows
then said that the user had refused. The stuck service was left as it was, and `fix_search` said that nothing was changed.

## 4. Entries of mails that are gone

**Known, measured before on the indexed guest** (the Q69 block of section 2.4), and it is one way they come about:

- Leaving a mailbox out of the index makes Windows take its entries out: 20,048 were gone 4.2 minutes after the rule.
- **A restart of the service in between loses that work for good.** Every entry was still there 6.5 minutes later, and after a
  reboot. So restarting the service - the cure for a stuck index - can itself leave entries over when such a removal was under way.
- `ISearchCatalogManager::Reset` took them out at once. It is the whole index, and an ordinary program may call it (section 3).

**Taken in again, the mailbox stays empty, measured on the indexed guest** (run 20261229-092038, a data file of 56 mails). With the
rule gone and Windows saying that it takes the mailbox in, the index held none of its mails 90 seconds later, two minutes after
`ReindexMatchingURLs` for everything below the mailbox (answered with `0x00000000`), and five minutes after a restart of Outlook.
Outlook tells Windows Search of a mail once. What makes it tell of all of them again is a reset of the catalog, which is what
Rebuild in Indexing Options does (section 3). Not measured: the same with an Exchange or IMAP mailbox.

**Going through everything does not bring it back either** (`QS`, run 20261229-124522, a data file of 68 mails beside three others with
342, 8 and 160,000). `ReindexSearchRoot` refuses the mailbox's own address, `0x80070057`: only what is registered as a root can be asked
for. For the root of all mail of the user it answers `0x00000000` in 5 ms. Windows Search was busy for some two minutes, took in
nothing of the mailbox, and stood at `IDLE 0/0/0` with 0 of its 68 mails when the watch ended after six minutes. The
others lost not one entry, and searches in them answered in 0.6 to 1.8 seconds all the time.

**Nor does asking for its mails by their addresses** (run 20261229-123311, the same mailbox). Windows Search took the request for one of
the 68 and held none 130 seconds later; it took the request for all 68, and held none another 130 seconds later. In a mailbox
it never lost, the same request brought back 16 of 16 mails, which its fetcher had passed over and its log named (section 3). So the
request seems to reach only what Windows Search still knows by its address: not measured, but both results fit it. A rebuild of the index is
the one way that is left.

**Follows from section 3:** Windows offers no question about one address, so a leftover and a missing mail cannot be told apart by
asking Windows. The folder's count says only the difference of the two. Comparing the lists of a folder whose counts differ
is the sure way, and it costs 2.5 s for 110,000 mails (measured on this workstation, the brief of question 260).

**Deleting leaves nothing over, measured on the guest** (run 20261226-063727). Outlook's list of both folders against the index's,
address by address, one to three minutes after each step:

| 60 mails, of which | Inbox | Deleted Items | left over | missing | twice |
| --- | --- | --- | --- | --- | --- |
| five deleted, everything running | 55 of 55 | 5 of 5 | 0 | 0 | 0 |
| five more deleted while the service was stopped | 50 of 50 | 10 of 10 | 0 | 0 | 0 |
| ten more deleted, and the indexer's process ended at once | 40 of 40 | 20 of 20 | 0 | 0 | 0 |

## Running it again, and what is left

The harness is `T2/LiveSearchTruthMeasurementTests` (its files are `T2/LiveSearchTruth*.cs`), `T2/SearchTruthHarness.cs` and `T2/SearchTruthStates.cs`, and
`Testbed/guest/Serve-SearchServiceRequests.ps1`, which does to Windows Search on the guest what a test may not do itself. The readings are
the output lines of the tests in the run's TRX file. Each test runs alone, on whichever indexed guest is free, and
only in a run given `-SearchServiceRequests`: in any other it writes a NOT RUN line.

    pwsh -File Testbed/host/Invoke-LiveTierOnGuest.ps1 -Kind Indexed -SearchServiceRequests -RunTimeoutMinutes 90 -FilterSuffix '&FullyQualifiedName~LiveSearchTruthMeasurementTests.Q9'

| Test | What it measures | State |
| --- | --- | --- |
| `Q1` | glued words | measured, section 1 |
| `Q2`, `Q5`, `Q8` | the search box, words with marks, the language number | measured, section 2 |
| `Q6` | ways to count, and how soon the counts agree | measured, section 3 |
| `Q7` | how long the index stands still behind a process that hangs | measured, section 3 |
| `Q9` | what a crash, a power cut, a shutdown or a hang leaves out, mail by mail and attachment by attachment; what gives it away; what brings it back | measured, section 3 |
| `QM` | a mail that is missing altogether, what brings it back, and what a third language number costs | measured, sections 2 and 3 |
| `QL`, `QF` | what decides the language a mail is cut in; the other forms of a word | measured, section 2 |
| `QA` | whether a word begins after an apostrophe, by the language of the mail | measured, section 2 |
| `QD` | a full disk | measured, section 3 |
| `QR` | an index built again, and whether Windows says that it is done before it is | measured for its first 22 minutes, section 3 |
| `QS` | a mailbox that was left out and is taken in again: whether going through one mailbox, or through all mail of the user, brings it back, and what the others answer meanwhile | measured, section 4 |
| `Q4` | leftover entries after a delete | measured, section 4 |
| `Q3` | the states of Windows Search while mail comes in and while its service is stopped | measured, section 3 |
