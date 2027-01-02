# Project Instructions

## Subfolder instructions

Before working in a subfolder, read any AGENTS.md from that folder up to the repo root that you haven't seen yet. Claude Code attaches them only when a file there is read: https://github.com/anthropics/claude-code/tree/main/mods/agents-md#where-it-still-differs-from-claudemd

## Changelog

**Every change worth telling somebody about gets an entry in `CHANGELOG.md`, under `## Unreleased`,
in the commit that makes it - written as the work lands, never reconstructed from `git log` at
release time.** The system is BrowserAI's, decided by the maintainer 2026-10-03 (Q123), in his
words: *"copy the release notes style and system and rules from the BrowserAI repo"*. Tests, the
testbed, documentation and the release pipeline get entries too, each with its own icon; a typo fix
does not. One entry per logical change: a follow-up to an unreleased entry amends that entry. Add to
`## Unreleased`; never replace what is there.

**An entry is an icon, a bold one-sentence headline, then the whole of what happened:**

    - 🐛 **A search of one folder finds its mail when the folder's name contains `%`.**
      Windows writes that character as a code in the index's address for a folder, so a folder
      called `50% off` is filed as `50%25 off`, and OutlookAI looked for the name as written.

- **The icon** is one of the twelve in the legend at the top of `CHANGELOG.md`, chosen for what the
  entry *is*, not for its group: a fix to a test or a test machine is ✅ under Fixed, a tool
  description or a note is 📝, and a fix that removes something is 🗑️.
- **The headline** is one sentence ending in a full stop, at most 100 characters, alone on the
  entry's first line. It says what is true now, in the present tense ("A failed move names the
  folders it created."), not an instruction ("Fix ..."). It is all the GitHub release shows of the
  entry, so it has to make sense on its own.
- **The detail** starts on the next line, indented two spaces and wrapped at about 100 columns. It
  is the whole of what happened - what was wrong, what changed, what was measured, the decision
  behind it - and it does not open by repeating the headline: five of the headline's words in a row
  is the headline said twice. No wrapped line may start with `-`, `+`, `*`, `>`, `#` or `1.`, which
  Markdown reads as a new list, quote or heading.
- **The group** is one of Keep a Changelog's, in this order and each at most once under
  `## Unreleased`: `### Added`, `### Changed`, `### Deprecated`, `### Removed`, `### Fixed`,
  `### Security`. Create the heading when it is missing. Within a group, what somebody using
  OutlookAI would notice comes first, and the project's own tests, testbed, documentation and build
  after it; a new entry goes at the top of its half. One blank line between entries.
- **Nothing the release page shows carries a character a person does not type**: no em dash, en
  dash, curly quote, ellipsis character or non-breaking space in a headline or the release
  preamble. A backticked code span is exempt. Write a hyphen, straight quotes, three full stops.
- **A released section is never modified** - any `## v...` heading and everything below it. A
  release refuses a changelog whose released sections differ from what the latest release's tag
  carries.

**The release preamble** is a few short paragraphs above the first group of `## Unreleased`: what
OutlookAI is and what this release changes, for somebody who has never seen it. It is written, or
re-read and brought up to date, when the release is cut. `-Execute` refuses without one, and only a
person can judge it.

**`pwsh -File Tools/Publish-Release.ps1 -CheckChangelog` checks every rule above that a script can**,
reading `CHANGELOG.md` and asking git for the newest release tag, that file as the tag carries it
and the remote's address, and writes the release body the next release would get to
`.work\release\changelog-check\release-body.md`. Run it after writing an entry. The script's
`-SelfTest` holds the real `CHANGELOG.md` to the same rules on the build VM, so a malformed entry
fails the build VM's run.

**Folding in entries written before these rules** - one line each, `- Fix X: details`, as on any
branch older than Q123: give each an icon and a group, turn its opening sentence or clause into a
present-tense headline, and keep the rest of its text, word for word, as the detail. When the
opening says something the headline cannot hold, add a sentence for it at the start of the detail.
Then run `-CheckChangelog`.

**What no script can check is whether a headline or the preamble reads as a person wrote it.** Write
what you would say to a colleague who asked: short sentences, a number where there is one, no
sentence announcing what it is about to say, no summary of what was just said, no "X rather than
Y". The fix is always the shorter sentence.

## TODO.md

**An item is either open or gone.** Decided by the maintainer 2026-10-03. When an item is done -
or decided, if it was a decision - delete it from `TODO.md`. Never tick it (`- [x]`), and never
leave a DONE, CLOSED or RESOLVED note behind. The record of what was done lives in git history,
the CHANGELOG and the runbook, not in the TODO list.

## Pushing

**Push every commit individually, as it is made.** Decided 2026-09-17, standing. Do not
accumulate a local backlog and push it in one go.

**One by one means the FIRST-PARENT MAINLINE, not `git rev-list` order.** A repository with
merges is a DAG, and the commits on a merged side branch are not fast-forwards from one
another - pushing them in `rev-list --reverse` order fails on the first side-branch commit
with *"the tip of your current branch is behind its remote counterpart"*. The sequence that
works is:

```
git rev-list --reverse --first-parent origin/master..master
git push origin <sha>:refs/heads/master      # for each, in that order
```

Each step advances `master` by exactly one mainline commit, and a merge carries its whole
branch with it. Measured 2026-09-17 on a 16-commit backlog: 12 mainline steps, all clean.

## Personal data (Q185, Q190)

**Nothing personal is committed: placeholders only, in every tracked file, commit message, TODO
item and release note.** Decided by the maintainer 2026-11-17 (Q190 (c)), after an audit found a
third party's shared mailbox, a delegate's name, a colleague's first name and his own machine and
mailbox details in this public repository - nearly all of it written by agents. That covers
people's names, e-mail addresses outside the reserved domains (`example.com`, `*.example`,
`*.invalid`, `*.test`), Windows user and computer names, paths under a real user's profile, account
SIDs, store and mailbox names from a real Outlook profile, real mail subjects, and keys and
certificates. Write `<user>`, `<computer>`, an address under a reserved domain, or "the Exchange
VM's mailbox" instead. The real values are in one place only: the maintainer's checkout,
`.work/personal-data/identifiers.json`, which maps each to the placeholder written in its stead.
Never copy a value out of it, nor out of `.work/history-audit-2026-11/`. The maintainer's name stays
in LICENSE and as the author and committer of his commits (Q186 (a)).

- **`Tools/Checks/check-personal-data.ps1` is the fifth guard** (Q190 (a)): the release runs it, and
  its `-SelfTest` runs on the build VM. It knows the identifiers from the private list alone - nothing
  about them is committed, not even a hash (Q196 (c)) - and checks generic shapes besides. The build
  VM runner copies the private list into each run, straight from the checkout to a VM that has no
  network and is reverted after the run, and never fetches it back; a run that finds no list says so
  on its summary's first line, and the tree check refuses to pass without one (exit 3).
  `Tools/Checks/personal-data.json` holds only a baseline: per file and rule, the occurrences HEAD
  may still hold, and not one more.
- **Git hooks run it on every commit and push** (Q190 (b)): `pwsh -File Tools/Install-GitHooks.ps1
  -Execute` puts them in the main repository's `.git/hooks`, which every worktree shares. A hook that
  refuses names the file, line and rule, never the value: write the placeholder and commit again.
  Never `--no-verify`.
- Run `Tools/Install-GitHooks.ps1 -Execute` again after a change to `Tools/Checks/check-personal-data.ps1` or
  `Tools/Checks/personal-data.json`: the hooks run a copy of them.
- A new identifier goes into the private list, and only there: the hooks, a release and the next
  build-VM run read it from that file.

## Build and Release

**There is no CI.** Decided by the maintainer 2026-10-03, in his words: *"Remove the git CI
pipeline. I want only the build and test suite to run on my pc. No CI pipelines on github."*
Nothing runs on GitHub: no build on a pull request, no code scan, no dependency review, no
Dependabot version updates, no release workflow. Tests and self-tests run on the build VM (the
section "Tests run on the build VM"); builds and the six guards run on this workstation; and a
release is `Tools/Publish-Release.ps1`, run here.

**Security checks run here, on every build and in every release (Q125, decided by the maintainer
2026-10-03).** Every build runs the .NET SDK's security analysers - every Security rule .NET 11
ships (`11.0-all` since Q172, 2026-11-18), each finding a build error:
`McpServer/Directory.Build.props` for the server's projects, `NetSecurityAnalyzers.targets`
(imported by `OutlookAI.csproj`) for the add-in, which says how and why. Fix a real finding;
suppress a false positive only at its site, with
`[SuppressMessage(..., Justification = "<why it is safe>")]`. And every release runs
`Tools/Test-VulnerablePackages.ps1` (no NuGet package with a known vulnerability, and no security
release of .NET after the runtime the mail server is pinned to) - step 7 below, and it runs alone at
any time.

**Risky calls happen only inside vetted wrappers, and anywhere else the build fails (Q173 (b),
decided by the maintainer 2026-11-18).** This took the place of the CodeQL scan the release ran
until then, which left with the move to the FSL-based licence: CodeQL's licence covers only
open-source code. A risky call is a file or folder written, created, copied, moved or deleted
(`file`), a Windows Search query - OLE DB command text, or an ADODB object to run one (`search`) -
or a program started (`program`). Each may happen only inside a class
`Tools/Build/RiskyCalls.targets` lists for its kind, with the reason what the class is given is
safe. The repository's `Directory.Build.targets` imports that file into every project, the add-in's
old-style one included, and after the compiler an MSBuild task built from
`Tools/Build/RiskyCalls.cs` reads the assembly and fails the build on a risky call outside the list
(OAIRISK001) and on an entry of the list that no longer holds (OAIRISK002). It reads the compiled
code, so a method group, a lambda, an async method, a P/Invoke and a late-bound COM call count as a
direct call does; a file opened only to read does not count, nor a handle opened only to ask Windows
about a file or a folder. The test suite, `OutlookAI.RemediationTools` and
`OutlookAI.AuditLogStress` never ship and are not checked; a scratch project under `.work` leaves
the check with `<ImportDirectoryBuildTargets>false</ImportDirectoryBuildTargets>` in its own project
file, and a tracked project never does.
**To add a wrapper:** put the call in a small class whose job it is; make that class check what it
is given before it calls - a path inside one folder it owns, a name with no folder in it, a command
built only from checked parts; and add a `RiskyCallWrapper` entry to
`Tools/Build/RiskyCalls.targets` - the class, its `Assembly`, the kinds it `Calls` and the
`Reason` - in the same commit. Never list a class to quiet the build: move the call into one that
checks. `T1/RiskyCallScannerTests` proves on controls that the scanner sees every shape of call.

**The release script** is the old release workflow, ported step for step, with the gates a
workstation needs added. `pwsh -File Tools/Publish-Release.ps1 -VersionBump X.Y.Z` is a DRY RUN -
everything except publishing; `-Execute` publishes. In order, it:

1. refuses to run elevated, and unless the working tree is clean, HEAD is `origin/master`'s tip (a
   dry run only notes that one) and `gh` is logged in;
2. derives the version: the latest GitHub release tag's base plus the bump, and HEAD's commit count
   plus one - the stamp commit - as the fourth part. No hardcoded version in the repo. The bump is
   **required**, in `major.minor.patch` form (`1.0.0` major, `0.1.0` minor, `0.0.1` patch), and
   `0.0.0` is rejected - every release bumps at least one component;
3. takes the release notes from the CHANGELOG's `## Unreleased` section - and **refuses if it holds
   no entries**: you must have release notes before creating a release. It also refuses anything
   that breaks the Changelog rules above, and with `-Execute` a section with no preamble (a dry run
   only notes that). Then it makes the **GitHub release body** from the section as the stamp commit
   will carry it: the preamble, each entry's icon and headline with a *read more* link to that
   entry's own lines in the tagged `CHANGELOG.md`, the icon legend, and a link to the whole section.
   A body over the 125,000 characters GitHub accepts drops the per-entry links; one still over it
   refuses with `-Execute` (a dry run only notes that);
4. checks that the certificate `OutlookAI.csproj` pins is in `Cert:\CurrentUser\My` with its private
   key and not expired;
5. runs the six guards under `pwsh` and `powershell.exe`, then `check-pinned-constants.ps1` against
   that certificate;
6. runs **D7 (c)** (below), and refuses to release if either comparison fails;
7. runs the security step (Q125): `Tools/Test-VulnerablePackages.ps1` - anything but exit 0 refuses,
   so also a security release of .NET after the pinned runtime, or no answer about one;
8. builds through `Testbed/host/Publish-AddInPayload.ps1 -ReleaseSigningThumbprint` - so the Q81
   guards hold for a release too - with the MCP server, RegisterAI and the VSTO runtime in the
   installer; it refuses a program file of another maker that `THIRD-PARTY-NOTICES.txt` does not
   name (Q218 (a)), or names at another version;
9. signs the installer by thumbprint with an RFC 3161 timestamp, reads the signature back, and
   refuses an installer over the 50 MB that the updater of 3.1.0.325 takes;
10. runs the whole non-live suite and every self-test of HEAD on the build VM - anything but exit 0
    refuses;
11. makes the stamp commit - `## Unreleased`, then `## v<version> - <date>` - with git plumbing, so
    neither the working tree nor any branch moves, and reads it back: the body's line ranges are
    lines of exactly that file;
12. with `-Execute` only: pushes that one commit to master (a fast-forward), runs `gh release create`
    with the signed installer, and fast-forwards master when that is the branch it ran from.

Everything lands in `.work\release\v<version>\`; `release.json` there is the record. It needs
Visual Studio with the Office workload, Inno Setup 6, the Windows SDK's signtool, the .NET 11 SDK,
`gh` logged in, and the staged VSTO runtime and RegisterAI (`Testbed/MEDIA.md`). Run it in the
background or with a timeout of 30 minutes or more: the build VM's run is inside it.

**D7 (c): the one piece of a self-test that runs on this workstation.** Decided by the maintainer
2026-10-03. The self-tests of `Testbed/host/Publish-AddInPayload.ps1` and
`Tools/Switch-AddInBuild.ps1` compare their stand-ins for Visual Studio's VSTO build tasks with
Visual Studio's real targets file, and on the build VM, which has no Visual Studio, they skip that
comparison. The stand-ins are what keep a build from registering the add-in in his Outlook (Q81),
and a Visual Studio update could silently reopen that hole. So before every release the release
script runs both comparisons - each script's read-only `-CompareInstalledTargets` - and refuses to
release if either fails or finds no Visual Studio. That comparison is the whole exception: never
run either script's `-SelfTest` here.

- **After committing, ALWAYS ask the user if they want to create a release.** If yes:
  0. **Ask whether he has run `Docs/release-manual-checks.md` on this release candidate** (Q74 D2,
     decided on his behalf 2026-10-03). Those checks write to his real
     mailbox, so he runs them himself and an agent never does; if he has not, say in one line what they
     cover and let him decide whether to release anyway.
     **Before that, build one test machine from nothing** by `Testbed/README.md` section 1, "Building a machine under a new
     name" (about two hours), and repair what the documents miss. This holds for a release that changes the test machines or
     their documents.
  1. **ALWAYS ask the version bump question.** Get the current version from the latest release tag via `gh release view --json tagName -q .tagName` and present options in A/B/C format showing current → new version. Example with latest tag v2.1.0.103:
     - A) Patch — 2.1.0 → 2.1.1
     - B) Minor — 2.1.0 → 2.2.0
     - C) Major — 2.1.0 → 3.0.0
  2. Run `pwsh -File Tools/Publish-Release.ps1 -VersionBump X.X.X -Execute` with the user's chosen
     bump, from a clean checkout of master with everything pushed. Without `-Execute` the same
     command is a dry run, for when he wants to see it first; its `release-notes.md` is the body
     the release page will show, and its first paragraphs are the preamble he should have read.
  3. Read its verdict: exit 0 and `RELEASED v<version>`, then `gh release view v<version>`. Any
     refusal names the step and its log under `.work\release\v<version>\logs\`.
- After a release, the script has fast-forwarded master in the checkout it ran from, when that had
  master checked out; anywhere else, pull the stamped changelog commit before continuing work:
  `git pull --rebase`.

## MCP Server (`McpServer/`)

- `McpServer/` holds the MCP server projects (`OutlookAI.McpServer`, `OutlookAI.ComHost`, `OutlookAI.Core`, `OutlookAI.Core.AddIn`, `OutlookAI.RuntimeSetup`, `OutlookAI.McpServer.Tests`, and two tools that never ship, `OutlookAI.RemediationTools` and `OutlookAI.AuditLogStress`). Build them with `dotnet build` **by explicit csproj path** — never via `OutlookAI.slnx`, which holds the VSTO add-in (MSBuild-only) and `OutlookAI.Core.AddIn`, which the add-in references, so that F5 in Visual Studio builds both (Q167 (a)).
- The non-live suite (`dotnet test --filter "Category!=Live"`) runs only on the build VM - the section "Tests run on the build VM" below. Tests marked `Category=Live` need Outlook and a mailbox: they run on the test VMs - the ones that need Exchange on the Exchange VM, `OutlookAI-Exchange` - and never on this workstation (Q116 (a), Mailbox Safety below).
- Developer documentation: `McpServer/README.md`.

## Classic Outlook gets no more updates

**Expect no future Outlook or Office updates; everything here may count on that.** Decided by the maintainer 2026-12-28
(Q223), in his words: *"expect no future outlook updates. this repo can count on that. the entire product line is end of
life."* So what was measured on the Office versions this repository names stays true: build no provision for a later
version, test against none, and weigh no choice by what an update might change. Several versions are still in use, so what
differs between those that exist still counts.

## Shared code (Q154)

**As a rule, no code is duplicated.** Decided by the maintainer 2026-11-17 (Q154), in his words:
*"refactor everything to bring this pattern everywhere relevant. I want as much code shared as
possible. And as a rule no code duplicated."* So share code instead of copying it: before writing
something, look for it, and use what is there. Logic that both the add-in and the MCP server use
belongs in `McpServer/OutlookAI.Core.AddIn`, which the add-in references through its net48 build, behind
a small interface - this ends the "Phase-6 no-coupling choice" that kept the add-in apart from
Core. The refactor of November and December 2026 folded the copies that existed, in the ways Q163 to
Q171 decided; `TODO.md` names the few left, and `McpServer/README.md`, "What stays written twice, and
why", the ones kept on purpose.

**The add-in may use one part of Core, the project `OutlookAI.Core.AddIn`**
(`McpServer/OutlookAI.Core.AddIn/`; Q164 (a)). Logic only the add-in runs moves there too (Q163 (a)),
and nothing in it attaches to Outlook, starts a COM apartment thread, opens a MAPI session or opens
the search index: the add-in runs inside Outlook's own process, where a hang or a crash in that code
takes Outlook down. `T1/AddInCoreReferenceTests` holds that. Code that part needs from elsewhere
in Core moves into it: it references no other project, so the compiler refuses any other part of Core.

## Tests run on the build VM, never on this workstation (Q94, Q102)

**Non-live tests and script self-tests run only through `Testbed/host/Invoke-TestsOnBuildVm.ps1`,
on the build VM `OutlookAI-Build` - never on the maintainer's workstation.** Decided by the
maintainer 2026-10-03, in his words: *"Move everything (except for the exchange tests because I
do not have exchange in the vms) to the VMs"* (Q94), onto a small dedicated build-and-test VM
(Q102 (b)). Proven the same day: master's non-live suite - 3,346 tests at `0a7fc7d`, every one
passing - and every self-test, in under four minutes (`Testbed/README.md` section 1c).

```
pwsh -File Testbed/host/Invoke-TestsOnBuildVm.ps1                    # this checkout's HEAD: the whole non-live suite and every -SelfTest
pwsh -File Testbed/host/Invoke-TestsOnBuildVm.ps1 <commit-or-branch>  # any revision: a merge to verify, another agent's branch
pwsh -File Testbed/host/Invoke-TestsOnBuildVm.ps1 -Filter 'FullyQualifiedName~T1.SomeTests' -SkipSelfTests
pwsh -File Testbed/host/Invoke-TestsOnBuildVm.ps1 -SkipSuite -SelfTestInclude 'Testbed/guest/*'
```

- **It tests a commit.** Uncommitted changes are not in the run, which says how many it left out:
  commit first - a work-in-progress commit is fine.
- **The exit code is the verdict:** 0 pass; 1 a test or self-test failed or was skipped - in the suite or the zone
  pass - a self-test's own count shows a failure or is missing, the suite hung, or the filter or a
  `-SelfTestInclude` pattern selected nothing; 2 the revision does not build; 3 not
  tested (the VM, the lock, a time limit); 4 refused. Results land in `.work\build-vm-runs\<run>\`
  of the checkout it ran from: `summary.txt`, `summary.json`, `vm\trx\suite.trx` - and
  `vm\trx\t3\suite-t3.trx`, the other half of the whole suite, which runs beside it since
  2026-12-28 - `vm\trx\zone.trx` and every log.
- **One run per VM, and the build VM is a pool** (2026-11-17): `OutlookAI-Build`, `OutlookAI-Build2`
  and `OutlookAI-Build3` - copies of one machine, `Testbed/host/TestbedPool.ps1` - and a run takes
  whichever is free; callers queue only while all are busy - first come first served, in a queue of
  files, asking Hyper-V nothing while they wait (2026-11-18). `-VMName` pins one. Run it in the
  background or with a timeout of 20 minutes or more - and in the background while the host is busy:
  a run also waits while the testbed is paused or the host is too busy with work at normal priority, up
  to its `-QueueTimeoutMinutes` (the section on test VMs below). Never use a VM by hand while runs
  may happen; to hold runs off one, take a lease on it with
  `Testbed/host/Set-TestbedLease.ps1 -VMName <vm> -Reason <why>` and release it after, with the same `-Reason`.
- **It runs in UTC** (Q126 (a), decided by the maintainer 2026-10-03), not in this workstation's
  W. Europe: with GitHub's UTC runner gone, it is where a zone-dependent test fails. A failure
  there that W. Europe would not show is a time-zone bug until shown otherwise - fix it with a T1
  test that pins it in both zones, never by moving the VM back (`Testbed/README.md` section 1c).
- **The tests that can read the machine's time zone run a second time, in W. Europe** (Q144,
  decided by the maintainer 2026-10-11): every run but a `-SkipSuite` one switches the VM to
  W. Europe Standard Time after the suite, runs the tests marked `[Trait("TimeZone", "Machine")]`
  again, and switches it back. `T1/TimeZoneMarkerTests` fails a test that can read the machine's
  zone and carries no mark; the failure names the call chain to the read. Mark it - on the method,
  or on its class when every test in the class reads the zone. **When you next touch a marked test,
  rewrite it to set its own zone**, as `T1/ComDateValueTests` does with `OddFixedZone` - the product
  function takes a `TimeZoneInfo`, and the test names a zone of its own - and drop the mark once
  the check no longer finds the test. Write a new test that way from the start.

**Live runs on the two test guests go through `Testbed/host/Invoke-LiveTierOnGuest.ps1`, one call
per run** (2026-10-03, `Testbed/README.md` section 4c) - never driven by hand:

```
pwsh -File Testbed/host/Invoke-LiveTierOnGuest.ps1 -VMName OutlookAI-Indexed [<commit-or-branch>] [-FilterSuffix '&FullyQualifiedName~X']
pwsh -File Testbed/host/Invoke-LiveTierOnGuest.ps1 -Kind Indexed [<commit-or-branch>]   # whichever indexed guest is free
```

Each Outlook guest has a clone - `OutlookAI-Indexed3`, `OutlookAI-Unindexed3` since the move to .NET 11
(Q172, 2026-11-18), copies of their source at its frozen checkpoint (`Testbed/host/TestbedPool.ps1`) -
and `-Kind` takes whichever guest of that kind is free. `-VMName` names one guest, a clone included.

It tests a commit, like the build-VM runner, and enforces the rest itself: the lease (it waits,
and never takes over one somebody else holds), the frozen checkpoint and a check of its clock,
Outlook started NOT elevated, `-RunLevel Limited` with the per-run opt-in, and on every path the
resting checkpoint, the guest saved and the lease released. The graceful restart and step 9a belong
only to a run from an unfrozen checkpoint (`-Checkpoint`). Exit 0 pass, 1 a test or a safety proof
failed, 2 the commit did not build or stage, 3 not tested, or tested and the guest not left as asked, 4 refused;
`summary.txt` in `.work\guest-live-runs\<run>\` says why. Run it in the background or with a timeout of an hour or
more; like a build run, it waits while the testbed is paused or the host is busy, up to its
`-LeaseWaitMinutes`.

**A run cleans up after itself, on both runners** (2026-12-26, after runs had filled the disk;
`Testbed/host/RunCopies.ps1` says why each rule is as it is). One that passed removes its copies of what
its commit can make again - archives, package feed, payloads, add-in build, build trees - and keeps every
log, result, TRX file, summary and screenshot, and one dump of every crash. One that failed or was not
tested keeps everything for an hour, so look at it within that hour: **the next run in any checkout of
this repository, yours or another agent's, clears the copies of every run that ended 60 minutes ago or more** (all checkouts
since 2026-12-28). It never touches a run that still goes, nor a build tree that holds uncommitted work.
So never delete a run's files by hand after it, and copy out of a run's folder what you still need of its
build. `Testbed/host/Clear-RunCopies.ps1` does the same without a run, and says what would go when it has
no `-Execute`; `-RepoPath <worktree> -KeepMinutes 0 -Execute` clears a worktree whose work is done at once.

**What stays on this workstation - this, and nothing else:**

- the six static guards, `Tools/Checks/check-*.ps1`, which only read files - run them under
  both `powershell.exe` and `pwsh`. The sixth, `check-wmi-queries.ps1` (238 (a), 2026-11-30), refuses a
  `Win32_Process` query, and `Win32_OperatingSystem` read with every property, in code and scripts -
  each costs the WMI service 0.6 to 0.8 s of processor - beyond the few `Tools/Checks/wmi-queries.json`
  lets stand, each with why: ask for what is needed instead, `Get-Process` or `-Property`;
- builds - `dotnet build` by csproj path, and the add-in build, which needs Visual Studio,
  through the two scripts "The add-in on the maintainer's workstation (Q81)" below names;
- releases - `Tools/Publish-Release.ps1` (Build and Release, above), which builds here and tests on
  the build VM, and runs D7 (c)'s two read-only `-CompareInstalledTargets` comparisons here;
- the security scan (Q125): `Tools/Test-VulnerablePackages.ps1`, which needs the internet the
  build VM does not have - in a release, and alone whenever wanted;
- and, until 2026-10-03, the Exchange-only read-only live tests (Q74) - which since Q116 (a) run on
  the Exchange VM instead: no live test runs here at all (Mailbox Safety below).

So no `dotnet test` runs a test on the workstation, live or not, and nobody runs a script's
`-SelfTest` here: the runner finds and runs every one of them on the VM. The one that does run here is
that of `Tools/Checks/measurement-gate.ps1`, which the guard `check-measurement-privacy.ps1` starts itself. D7 (c) runs
one comparison out of two self-tests here, and only that, before a release.
`dotnet test --list-tests`, which builds and discovers and executes no test, stays usable here -
it shows what a filter selects before a run on a VM starts.

## Every test machine can be built from nothing, from this repository

**The data and the knowledge to build each test machine from nothing are in this repository.** Decided by the maintainer
2026-12-31, in his words: *"I do want the data and knowledge required to build the VMs from nothing to be in the repo. As it
should all be reproducable. And also, our license may run out forcing us to rebuild it all."*

- A step done by hand on a machine, a setting, a configuration or made-up test data is finished only when the repository has
  it, as a script, a file or a document. What stands only under `.work/`, in a checkpoint or somewhere else on the PC counts
  as missing.
- What a public repository cannot hold - Microsoft's install files, product keys, passwords, the mailboxes at Microsoft -
  is named in `Testbed/MEDIA.md` or `Testbed/README.md`, with where it comes from, its exact version and hash where it has
  one, and how to get it again.
- The test of it is a fresh clone of this repository on a PC that has nothing else of it.

## Test VMs stay saved unless in use

**Every test VM is saved to disk whenever nothing is using it - never left running, never
paused.** Decided by the maintainer 2026-10-03, in his words: *"Keep them off (and saved to disk
not standby in ram) if you do not need them. Make sure they are off when we end this session or
I will forget and lose performance the coming months."*

- Take a lease (`Testbed/host/Set-TestbedLease.ps1`, always with a `-Reason`) before starting or using a VM, and hold it
  for as long as you use it.
- `Save-VM` it when more than about ten minutes without guest work lie ahead, and when your task
  ends - then release the lease.
- Before a session ends, every test VM is saved: `Get-VM OutlookAI-*` shows none running unless
  a live lease says something is still using it. The pools' clones (2026-11-17,
  `Testbed/host/TestbedPool.ps1`) are test VMs like any other: the same settings, leases and
  idle-saver, which watches every pool member.
- Two backstops, not a licence to leave one running: the `OutlookAI-TestbedIdleSave` task saves
  any running testbed VM that has no live lease and has been up ten minutes, every fifteen
  minutes (`Testbed/README.md` section 5b); and no test VM starts with the host
  (`AutomaticStartAction Nothing`, `AutomaticStopAction Save`).
- **No scheduled task on this workstation may start `powershell.exe`, `pwsh.exe` or any other
  console program directly.** Each run opens a console window - a Windows Terminal window here -
  that takes the maintainer's keyboard focus; the idle-save task did that every 15 minutes until
  2026-10-03. Start it through a GUI-subsystem launcher instead, as
  `Testbed/host/Invoke-TestbedIdleSave.vbs` does (`wscript.exe`, the window hidden from creation).
  The same goes for any background process a script starts on this workstation: hide it AT
  CREATION (`Start-Process -WindowStyle Hidden`, `-NoNewWindow`, `CREATE_NO_WINDOW`, or `SW_HIDE`
  in the startup info, as the build-VM runner's janitor does) - never `powershell.exe
  -WindowStyle Hidden`, which hides a console window only after it has already taken focus. And run it
  below normal priority (question 268, 2026-12-28): what an agent starts inherits that, what WMI or a
  service starts does not.

**A new run starts only while the host has room for it, and never while the testbed is paused.**
Decided by the maintainer 2026-11-18 (Q195 (e)), after every VM running at once held the host's 32
processors at 82 to 100 % busy and slowed his own work. Both runners and `New-TestbedClone.ps1 -Execute`
wait - holding no VM's lock or lease, and saying what they wait for and since when - while the host's
processors were 70 % busy or more with work at normal priority or above over the last 30 seconds, the VMs
other runs took in the last two minutes counted at their size - work at low priority does not count, because
Windows takes a processor away from it as soon as anything else wants one (question 268, decided 2026-12-28) -
while the test VMs in use would hold more than half of the host's logical
processors with the new one - 16 of its 32 (237 (a), decided on his behalf; 12 until 2026-12-28) - while a run queued
before it would have to wait longer because of it (first come first served over all kinds of test VM since 2026-12-28,
decided on his behalf: a later run passes a waiting one only where that costs it nothing) - while its available memory
would not cover the new one and what the VMs in use will still take, each at its realistic size, with 16 GB
kept free (236 (d)) - and while the pause switch is on. The switch is his, for when he needs
the PC - for gaming, say. Runs already going finish; nothing new starts until it is off:

    pwsh -File Testbed/host/Set-TestbedPause.ps1 -On -Reason 'gaming'
    pwsh -File Testbed/host/Set-TestbedPause.ps1 -Off
    pwsh -File Testbed/host/Set-TestbedPause.ps1          # is it on; the load; what waits and runs

An agent turns the switch on or off only when he asks for that in the current message. It pauses no
VM: a VM is saved, never paused, as above. `Testbed/README.md` section 5b has the rest.

## The Outlook test guests' clocks are frozen (Q130)

**`OutlookAI-Indexed` and `OutlookAI-Unindexed` - and their clones - run with Hyper-V time
synchronisation OFF, and every live run restores the frozen checkpoint `Testbed/testbed.json`
records under `frozenClocks`, whose clock stands just after the guest's test data was built.**
A clone rests on a copy of its source's, under the same name and at the same instant. Decided by the maintainer
2026-10-03 (Q130 (a)), so the test data never ages. Never re-enable time synchronisation on either
guest, and never restart or cold-boot one during a run - both bring its clock back at the real
date. `Testbed/host/Restart-Guest.ps1` refuses a frozen guest; `-Refreeze` is for work outside a
run, before a new frozen checkpoint (`Docs/live-tier-on-the-vm.md` section 4.5). The build VM and
`OutlookAI-Exchange` are never frozen: both need real time.

## Dependencies

**No external applications and no licensed components. Ever.** Decided 2026-09-15, standing.

This is not a preference about tidiness — it is a hard constraint on every design decision, and
it has already excluded an otherwise-ideal answer. When the question "how do we create an Outlook
POP3 account programmatically" was researched, the only off-the-shelf component that can do it
(Redemption, $299.99 distributable / $899.99 with the profile library) was ruled out on this rule
alone. Its distributable tier also excludes open-source projects, and this repository is public.

**What this permits.** Anything that ships with Windows or with the .NET Framework already
present on the machine: Extended MAPI through the stub `mapi32.dll`, `System.Windows.Automation`
(UIAutomation), `Add-Type` (the Framework's own `csc.exe`, which needs no SDK), the Office
Deployment Tool, `oscdimg` from the Windows ADK. None of these is an install the project owns. Also what the build uses
already: the .NET 11 SDK and its runtime, which setup takes from a package beside it or downloads from Microsoft, and Microsoft's and
the test framework's NuGet packages under a permissive licence.

**What this forbids.** Purchased libraries, third-party COM components, anything requiring a
licence key, and anything a rebuilder would have to download and install beyond the media
`Testbed/MEDIA.md` already names as preconditions.

**Do not re-litigate this per task.** If a route appears blocked without a paid component, the
answer is to question the requirement, not the rule — see `Testbed/README.md` section 4b-ii for the
routes to a POP3 account without a bought component.

**One exception, decided by the maintainer 2026-09-24 (Q71): a loopback mail sink for the test
VMs.** A ready-made open-source mail server is permitted for this one job, so that the live tests
that send mail can run on the VMs. Conditions, all of them: free and open source under a
permissive licence; no licence key, account or telemetry; staged offline as media in
`Testbed/MEDIA.md` and pinned by a hash its own maintainers publish; installed only on the test
guests, never on the maintainer's workstation. `Testbed/MEDIA.md` names the tool and version.
That exception does not generalise to "open source is fine".

**A second exception, decided by the maintainer 2026-10-03 (Q111): internet for the Exchange VM.**
`OutlookAI-Exchange` - and only it - has a network route out (Hyper-V's Default Switch NAT) and signs
in to his Microsoft 365 tenant, because its mailboxes live there: the real one (Q108) and, since
2026-10-08, the test account (Q137). Conditions, all of them:
that one VM, nothing else on it but what `Testbed/MEDIA.md` already names (no new media, no licensed
component, nothing downloaded and installed beyond the Office the Office Deployment Tool installs from
`Testbed/media/office-ltsc2024.xml`, save Q206's fallbacks below); its sign-in through
`Testbed/host/Invoke-ExchangeSignIn.ps1`, whose credential is read only on the host, in memory
(`Testbed/host/Get-ExchangeCredential.ps1`), and reaches the VM only as keystrokes; device
registration with the tenant declined; Windows' own updates held back while a live run goes, and
put in in one planned moment, at most 35 days apart (2026-12-30, runbook section 4.23).
Every other test VM stays offline. This is not "test VMs may have internet". Since 2026-11-17 the
OutlookAI add-in itself is installed there too (Q140 (b)).

**Q161 (c), decided by the maintainer 2026-11-17: Outlook on the web on the Exchange VM, to measure
roaming signatures.** An agent may sign in to Outlook on the web there. Conditions, all of them:
`OutlookAI-Exchange` only; the test account only - the account `Testbed/testbed.json` records as the
hub - never the Exchange VM's mailbox; Windows' own browser, Edge; the password and the TOTP code typed
as keystrokes from the host's DPAPI store, as `Testbed/host/Invoke-ExchangeSignIn.ps1` does; "Stay
signed in" and
device registration declined; signed out afterwards, and the VM restored to its checkpoint.

**Q206 and Q220, decided by the maintainer 2026-11-18 and 2026-12-15: Office on the Exchange VM,
when it cannot create items.** Its Office LTSC 2024 was never activated, and past its grace Outlook
there creates no item through its object model (runbook §4.4a). Q206 set the order in his words:
*"a with fallback to b with fallback to reporting to me for spla mak keys"*. His Q220 answer took
the middle step out, and his words of 2026-12-31 put a new build there, so the order is now:
- first, Office's own grace-period reset, `ospprearm.exe`, which comes with the Office installed
  there. Each installation has three uses. The machine was built anew on 2027-01-02, and all three are left;
- once the resets are used up, the machine built anew from this repository, on his words of 2026-12-31
  (*"our license may run out forcing us to rebuild it all"*): a new installation has its 30 days and its
  three resets whole, and needs no key (runbook §4.4a, "When Office's licence runs out");
- or a volume key (SPLA MAK) that the maintainer supplies, which an agent never obtains any other way
  (Q220 (c)).

Microsoft 365 Apps, Q206's middle step, is no longer part of it. Every other condition of Q111
stands, and no other test VM gets any of these.

**A third exception, decided by the maintainer 2026-11-17 (Q187): git filter-repo, for the one
history rewrite of Q185.** `git filter-repo` 2.47.0 is a single Python script under the MIT licence,
already installed on this workstation through pip together with the Python it runs on. Conditions,
all of them:
- **that tool, for that rewrite**: the one that takes Q185's personal data out of the history, at
  the quiet point Q191 names, and its trial runs. Nothing else, and not again without a new decision;
- **on this workstation only**, on a fresh `--mirror` clone under the gitignored `.work\`, with its
  rules there too, because they hold the values. Never committed, never installed into the product or
  put in the installer, never staged on a VM, never run by a script in this repository;
- **proven before anything is pushed**: the same number of commits, and the audit's scanner finding
  no value in the result. The force-push needs the maintainer's explicit word (Q191).
It was used on 2026-12-31, on his word of 2026-12-28 (question 283 (a)), and that used it up: the history rewrite is done.
**A clone, branch or patch series made before that evening is never merged or pushed**, because one merge brings the whole
old history back; carry what it holds over as a patch file on the new `master`. It does not generalise to "Python is fine",
nor to other history tools.

**A fourth exception, decided by the maintainer 2026-12-15 (Q246, Q250, Q252): RegisterAI, his own registrar.** In
his words, *"do it the same as browserai"*, and the same evening *"I want registration (if enabled in the browserai
settings and by default it is) to make sure the registration is re-done if need be on every install, update and
launch so that it follows the settings as set in browserai"*. And 2026-12-26: *"I'd rather have outlookai and browserai
not specify any speccific harness and just call registerai. Registerai then registers everything it supports and
reports it if there is any issue."* So OutlookAI keeps its mail server registered in every AI app RegisterAI knows and
finds, as OutlookAI Settings say, through `RegisterAI.exe` - his own program, from his own repository, under his own
RegisterAI License (FSL 1.1, MIT after five years) - and the installer carries it. Conditions, all of them:
- **the one release `Testbed/MEDIA.md` names**, staged once under the gitignored `.work\media\` and held by
  `Testbed/host/Publish-AddInPayload.ps1` to the SHA-256 and length its release's own `SHA256SUMS` publishes;
  never downloaded by a build, and moved to a new version only by a deliberate edit of that pin;
- **installed only at `{app}\RegisterAI\`** and run only by OutlookAI's own code (`McpClientRegistrar` and
  `McpClientReconciler`, through `RegisterAiTool`, which starts no file but `RegisterAI.exe`) - by setup's helper,
  by the add-in at every Outlook start and by OutlookAI Settings;
- **no code of OutlookAI's names an app to decide where it registers** (2026-12-26): *"If at a later date we add more
  providers and harnesses to registerai I do not want to have to change the code of browserai or outlookai other than
  including the latest registerai."* The switches in OutlookAI Settings are RegisterAI's own results too. An app is named
  only by an id that came from RegisterAI: one a person switched off, to leave it out of a `register`
  (`McpClientReconciler.HarnessArguments` alone) and to take OutlookAI's entry out of it (his choice of 2026-12-27:
  `register` never removes); and Codex, to take off its entry the two time limits OutlookAI's own builds wrote there from
  2026-12-21 to 2026-12-26 (`RegisterAiOptions.LimitsToTakeOff`), and Claude Code, for the switch and the copy of its
  configuration that OutlookAI up to 3.1.0.325 kept;
- **it changes an app's configuration only through that app's own command**, with two exceptions, each a line
  RegisterAI writes itself because the app has no command for it, and takes out again when OutlookAI is unregistered:
  - decided by the maintainer 2026-12-21 (BrowserAI's question 232 (b); `QUESTIONS.md` decision log): the line in the
    person's own Claude Code settings that lets Claude Code use OutlookAI's tools without asking. It also goes when a
    person turns the switch off;
  - with *"Registerai then registers everything it supports"*, above: OutlookAI's entry in DeepSeek Harness, one line
    in the person's own `cordis.patch.yml`, written under that app's own lock once the app has approved a copy of the
    file.
It does not generalise to his other programs, nor to "the maintainer's own is fine".

## The add-in on the maintainer's workstation (Q81)

**Outlook on the maintainer's workstation loads the add-in only from a folder no build writes
into.** Decided by the maintainer 2026-09-27 (Q81), in his words: *"I want to be able to ask you to
put the dev build on my machine if I want to test it for a release. I do not want it on my machine
whilst agents are still actively building it."* Until then every plain build of `OutlookAI.csproj`
registered itself with the Outlook on the machine that built it, so his Outlook quietly loaded
whichever build folder had been built last.

1. **Agents never register or install the add-in on the maintainer's workstation** — not with the
   installer, not with a hand-written registry value, not with a build. The one exception: he asks
   for it **in the current message**, and then only through `Tools/Switch-AddInBuild.ps1` —
   `-Commit <rev> -Execute` puts a dev build on, `-Restore -Execute` puts the installed release
   back, `-Status` says what Outlook will load. A request in an earlier message, from another
   agent or in a plan is not a request.
2. **Agents build the add-in only through `Testbed/host/Publish-AddInPayload.ps1` or
   `Tools/Switch-AddInBuild.ps1`** (`-BuildOnly` when a build is all you need). A release builds
   through the first: `Tools/Publish-Release.ps1` calls it with `-ReleaseSigningThumbprint`. Both build a commit
   from a `git archive`, restore the packages of `OutlookAI.Core.AddIn`, which the add-in references
   (Q167 (a)), stand in the VSTO tasks that write the registry, and prove the host
   unchanged afterwards. `OutlookAI.csproj` no longer registers anything when built outside Visual
   Studio, but a commit from before that change still does — so no plain `msbuild` of the add-in,
   and never `BuildingInsideVisualStudio=true` on a command line, which turns registration back on.
3. **Outlook on the workstation never loads the add-in from a folder any build writes into** — not
   `bin\Debug` or `bin\Release`, not a worktree, not `.work`. A dev build is copied to
   `%LOCALAPPDATA%\OutlookAI\DevBuilds\<folder>` first, and only that copy is registered. If
   `-Status` shows Outlook pointed at a build folder, say so and offer `-Restore`; do not change it
   unasked.

Visual Studio is the maintainer's own tool and keeps registering: F5 builds `bin\Debug`, points
Outlook at it, and leaves it pointed there after the debugging session. `-Status` shows that, and
`-Restore` puts the release back. The script never touches the MCP server, never runs elevated, and
never starts, quits or kills Outlook — a change takes effect at the next Outlook restart.

## Mailbox Safety (MANDATORY — live tests touch REAL mailboxes)

**NO LIVE TEST RUNS ON THE MAINTAINER'S WORKSTATION — NOT EVEN A READ-ONLY ONE.** Decided by the
maintainer 2026-10-03 (Q116 (a)), once the Exchange VM had run the Exchange tests green; before that
the workstation was read-only for live tests (Q69, Q72: *"run read-only and always only read-only!"*)
and ran only the Exchange-only tests, read-only (Q74). Code enforces it, through the machine's
profile: the workstation's settings declare no `machineProfile`, which reads as `Production`, and
`LiveTestSettings.Load` refuses a Production profile before any fixture starts. Q74's gates stay
beneath it as a floor - a Production profile refuses every in-process write and every write-capable
MCP tool. **Never edit the workstation's settings file, never re-declare its profile, and never set
the live opt-in there.** `Testbed/README.md` section 4d.

**The Exchange VM, `OutlookAI-Exchange`, holds a REAL mailbox** (Q108), with
production mail of lower value than the maintainer's others. Every live test needing Exchange runs
there (`Testbed/README.md` section 4e), and his conditions bind it, in his words - only *"in such a
way that it does not touch [non-test] data in the mailbox and in such a way that it keeps the mailbox
clean after the tests"*; *"legitimate mail in there should not disappear and it should not be buried
in test mail forever"* - read, as he confirmed (Q129 (a)), as **touch nothing that is not test data**:
tests create, change and delete only their own tagged items, and remove every one of them again.
Since 2026-10-08 the VM also holds his dedicated test account, which he settled as its writable hub
on 2026-10-11 (Q137): the live tier writes there and nowhere else, under the Phase 2 write-safety
design as built (runbook §4.4, profile `ExchangeTestAccount`), and the real mailbox is a read-only
bystander no test writes. A checkpoint undoes nothing on the
Exchange server: every write there is permanent, and its cleanup rests on the tested sweep alone.
Nothing may be sent or addressed to anyone but the test account itself (Q110). The rules below bind every
live run, on every VM.

`Category=Live` tests run on test machines only, against made-up mailboxes and, on the Exchange VM, beside a **real mailbox to which the profile has full write access**. Treat every live run as an operation on production data. A past incident mass-deleted real mail (fully recovered) because an agent improvised a cleanup script — these rules exist so that never repeats. They are non-negotiable and apply to every agent, every session, whether or not live tests are the task:

1. **Never mutate mailbox items from ad-hoc shell code.** No PowerShell, no raw COM one-liners, no throwaway scripts. Creating, deleting, moving or editing an item happens **only** through the project's tested helper code (`LiveOutlookTestMailer` and the live fixtures) or the shipped MCP tools. If cleanup needs something the helpers cannot do, extend the helpers with tests — do not improvise.
2. **Never pattern-match subjects shell-side.** PowerShell's `-like "*[tag]*"` treats `[...]` as a character-class wildcard, so it matches nearly every subject — that is exactly how real mail was destroyed. Deletion selection is **EntryID allowlist AND ordinal tag match, both required**; every test-created item carries a subject tag matched **ordinally** — `[OutlookAI-McpTest]` for live-tier artifacts, `[OutlookAI-Corpus]` for measurement-corpus items. **The two are deliberately different strings so that an artifact sweep can never select a corpus item**, and `T1/CorpusTagSeparationTests` enforces that they stay different (not merely unequal — neither may contain the other).
3. **Writes only in the designated test mailbox** (see the gitignored live-test settings). Every other account and **all** delegate/shared mailboxes are read-only for tests. One exception (decided by the maintainer 2026-12-31, question 291): on the two offline Outlook guests and their clones, whose mailboxes are made-up data files, tests may also write contacts, and one contacts folder of their own, in the identity mailbox, where the identity tests already make and delete drafts. The `StoreWriteAllowlist` guard enforces this in code: a write aimed anywhere else throws instead of running. Logs and failure messages never print other stores' subjects or bodies.
4. **Every live run must end with zero tagged artifacts**, proven by the post-run sweep — which covers Drafts, Inbox, Sent Items, **Outbox**, Deleted Items, **Junk Email**, the **Sync Issues subtree** (Conflicts / Local Failures / Server Failures), and **Contacts and Calendar with their subfolders**, plus test folders removed deepest-first. A sweep that could not read all of them says "not proven", and that run does not count as clean.
5. **A live run may not lose mail anywhere.** The per-store count tripwire snapshots every store's mail folders before and after; any item-count **decrease**, or any folder added/removed, outside the test mailbox fails the suite loudly. Two things are noted and do not fail: a mail that was only filed in another folder of the same mailbox, and fewer items in the folders Outlook empties by itself (Deleted Items, Junk Email, Sync Issues). It reads contacts folders and calendars too, where a contact that only **changed** outside the test mailbox fails it as well. No snapshot ⇒ the live tier refuses to run.
6. **Signatures are user data.** Tests may only create/update/delete signatures prefixed `OutlookAI-McpTest-`; the `SignatureDirectorySnapshot` guard (SHA-256 before/after) must run and the suite must leave the user's real signatures bit-identical. `manage_signature` tests restore any registry defaults they touch.
7. **Outlook lifecycle:** never `taskkill` OUTLOOK.EXE. Graceful `Application.Quit()` only when no unsent compose windows are open and the Outbox is empty — and release COM references BEFORE quitting (quitting while refs are held zombifies the process). Prefer leaving Outlook headless.
8. **Run live tests only via the suite**, and only as `Testbed/README.md` sections 4c and 4e describe: on a test guest or the Exchange VM, through `Testbed/guest/Register-InteractiveTask.ps1`, with the per-run opt-in they give - and never on the maintainer's workstation (section 4d). Every live test refuses to start without that opt-in (decided 2026-09-24): an accidental name filter once selected live tests, and in a checkout holding a real settings file it would have run them. **Never set the opt-in on the maintainer's workstation** - see the paragraphs above these rules. The suite's fixtures enforce the snapshots, allowlists, tripwire and zero-artifact sweeps. Never perform mailbox operations outside it during testing.
9. **A picture of the screen shows only test data** - on a test guest, and never another mailbox's folders, list or search results.
10. **Contacts are mail under these rules** (question 274, decided by the maintainer 2026-12-28). A test contact, contact group or contacts folder, and every birthday Outlook makes of one, carries the tag, is recorded by its EntryID and is gone when the run ends. **No contact with a birthday or an anniversary is made on the Exchange VM** until it is measured whose calendar gets the birthday: the default mailbox there is the real one. Nothing of a real contact is printed, in a log, a failure message or a results file: counts and yes or no only.
