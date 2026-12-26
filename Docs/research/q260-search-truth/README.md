# Question 260: what the new search rests on, measured

Four questions about Windows Search and Outlook's own search box, for the search that either answers correctly or refuses
(question 260, option (e)). Written 2026-12-26. Every statement below says where it was measured; what was not measured is
in its own section, and it is most of questions 1, 2 and 4: **no test guest ran that night.** The testbed's
gate starts no run while the host's processors are 70 % busy or more. It let one build through at 02:20, at 64 %; from
02:37 to 03:36 every reading was 91 to 100 %, and no run got a guest.

"This workstation" is Windows 11 build 26300 with Outlook 16.0.14334. What ran there was read only and not elevated: two
scripts in this folder, which read HTML files they wrote themselves and ask Windows Search about its own state. Neither
queries the index for mail or starts Outlook.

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

These are the three kinds of glued word found in mail on this workstation - a link's first word, a word after an image,
lines without white space - and they come out of an unchanged file of Windows. So **a clean PC with the same file has the
fault: inferred, not measured on one.** The live test that measures it on the indexed guest, with mail received over POP3 and
drafts, is written and compiles (`Q1_GluedWords_OnThisMachine`); it also prints the guest's version of `nlhtml.dll`.

Not established: that Outlook's part of the index passes a mail's HTML to this reader unchanged. The match of all three
kinds says so; no trace does.

## 2. What Outlook's search box asks: not measured

Nothing was measured. The live test is written and compiles (`Q2_WhatTheSearchBoxShows_AgainstTheIndexsSql`): 30 mails that
each hold the word in one place, 32 queries, the box's list against seven SQL conditions, and Outlook's own queries as
Windows Search logs them.

[Microsoft's help](https://support.microsoft.com/en-us/office/how-to-search-in-outlook-d824d1e9-a255-4c8a-8553-276fb895a8da)
says the box finds words that BEGIN with what is typed ("ray" finds "Raymond", not "disarray"), that "365" does not find
"Microsoft365", and that quotes round one word change nothing. Documented, not measured, and written for no
version in particular. OutlookAI asks whole words, so by that text it misses mail the box shows. The candidate condition, one `CONTAINS(*, '"word*"')` for
each word joined with `AND`, is a guess until this test has run.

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
