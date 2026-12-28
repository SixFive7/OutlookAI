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
| `1.234,56` | the amount whole, uncut |
| `zebrafinch_part` | whole: an underscore does not cut |
| `-walnut`, `NOT walnut` | the word shut out; `AND` and `OR` work in capitals only, in small letters they are words |

The rule that follows: cut an unquoted word at every character that is not a letter, a digit or an underscore, ask each piece with a
star, all required; in quotes, turn those characters into spaces and ask one phrase without a star. 42 of the 50 queries
compare the rule with the box, over the 17 properties below: **38 gave the box's list.** The other four are the operators
`-walnut`, `AND` and `OR`, which the rule does not know, and `"zebra-finch"`, which it still sent with its hyphen: 23 mails too many,
where Outlook's phrase with the space gave the box's list. Over every property (`CONTAINS(*, ...)`) two more differ, with mails too many:
`zebrafinch#1` and `zebrafinch not walnut`.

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

**Measured before, on the indexed guest** (`Docs/live-tier-on-the-vm.md`, the Q69 block of section 2.4, and section 8 items 22
and 24):

- "Finished" took all three together: the queues at 0, the status IDLE and the row count standing still.
- 19,800 mails were queued in the first minute of an Outlook start and indexed 7.6 to 9.6 minutes after it.
- After a reset, a store no open profile holds keeps only its own row and nothing below it. It is empty and Windows says IDLE.
- `Store.IsInstantSearchEnabled` read False for a store whose mails were being indexed: no evidence either way.

**What that lets the check conclude, and what it does not:**

| Reading | What it means | How sure |
| --- | --- | --- |
| counts equal | answer | the counts decide, not the status. One leftover and one missing mail cancel out (section 4) |
| counts differ, queue above 0 or status not IDLE | busy, or stuck | cannot be told apart in one reading. The stuck index of 23 December read PROCESSING_NOTIFICATIONS with a growing queue, as a working one does. Falling queue or rising count means busy |
| counts differ, IDLE, queues 0 | Windows considers itself done | unreadable, left over, or out of scope. Not measured: whether a mail that just arrived shows this for a moment too |
| the service is not running | stopped | certain, by the service manager, before the index is asked |
| `IncludedInCrawlScopeEx` says no for the mailbox | left out of the index | certain, at once, and it needs no rights |

How long is stuck: one item may take 20 s between pieces, a filter process 120 s, and four retries 120 s apart make 8
minutes. That is arithmetic from the registry, not a measurement. A mail that keeps failing may hold the queue that long.

## 4. Entries of mails that are gone

**Known, measured before on the indexed guest** (the Q69 block of section 2.4), and it is one way they come about:

- Leaving a mailbox out of the index makes Windows take its entries out: 20,048 were gone 4.2 minutes after the rule.
- **A restart of the service in between loses that work for good.** Every entry was still there 6.5 minutes later, and after a
  reboot. So restarting the service - the cure for a stuck index - can itself leave entries over when such a removal was under way.
- `ISearchCatalogManager::Reset` took them out at once. It is the whole index. It was run elevated; whether an ordinary
  program may call it is not measured.

**Follows from section 3:** Windows offers no question about one address, so a leftover and a missing mail cannot be told apart by
asking Windows. The folder's count says only the difference of the two. Comparing the lists of a folder whose counts differ
is the sure way, and it costs 2.5 s for 110,000 mails (measured on this workstation, the brief of question 260).

**Not measured:** whether deleting mail while the service is stopped or crashes leaves entries, and the three cures short of a
rebuild. The live test is written and compiles (`Q4_EntriesOfMailsThatAreGone`). It tries `ReindexMatchingURLs` for one folder,
the mailbox left out of the scope and taken in again, `ReindexSearchRoot`, and telling the indexer that one address was deleted
(`ISearchPersistentItemsChangedSink::OnItemsChanged`), the call an indexed store makes itself. If that last call works without
administrator rights, it also breaks an index on purpose, one mail at a time, for the tests of the check.

## Running what is left

The harness is `T2/LiveSearchTruthMeasurementTests` with `T2/SearchTruthHarness.cs` and `T2/SearchTruthStates.cs`, and
`Testbed/guest/Serve-SearchServiceRequests.ps1`, which stops, starts, ends and resets Windows Search on the guest when a test
asks. The runner starts it with `-SearchServiceRequests`. The C# has compiled on this workstation; the guest script and the
runner's switch have only been parsed. None of it has run on a guest.

    pwsh -File Testbed/host/Invoke-LiveTierOnGuest.ps1 -Kind Indexed -FilterSuffix '&FullyQualifiedName~LiveSearchTruthMeasurementTests.Q1'
    pwsh -File Testbed/host/Invoke-LiveTierOnGuest.ps1 -Kind Indexed -SearchServiceRequests -FilterSuffix '&(FullyQualifiedName~LiveSearchTruthMeasurementTests.Q2|FullyQualifiedName~LiveSearchTruthMeasurementTests.Q3|FullyQualifiedName~LiveSearchTruthMeasurementTests.Q4)'

The readings are the output lines of the tests in the run's TRX file. The second command measures question 4 before question 3,
which throws the index away at its end; it needs about 45 minutes of guest time after a build that took 16 minutes on the busy
host.
