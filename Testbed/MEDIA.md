# Installation media — the precondition nobody wrote down

**Staging media is step zero.** The rest of `Testbed/README.md` assumes you can install Windows
and Office; neither is in this repository and neither can be, so this file records what is
needed, what this machine already has, and what has to be obtained.

This exists because the gap was discovered the expensive way: a rebuild was authorised, and the
survey done immediately before it found **no Windows installation media anywhere on the host**.
Had the old VM been destroyed first, as the instruction literally said, the testbed would have
been unrebuildable. Hence the rule at the bottom of this file.

## What is needed

| | Needed | On this machine (checked 2026-08-24) |
| --- | --- | --- |
| Windows | A Windows 11 x64 image | **STAGED 2026-08-24**: `.work/media/Win11_25H2_EnglishInternational_x64_v2.iso` (7.9 GB, gitignored). Consumer multi-edition, volume label `CCCOMA_X64FRE_EN-GB_DV9`, so it carries Pro. |
| Office | Office Deployment Tool + a configuration | **STAGED**: `.work/office-odt/` (gitignored), holding `setup.exe` and `Workstation.xml`. A testbed-specific `Testbed.xml` sits beside them — see below. |

### Windows — staged, and it is NOT the edition the old guest ran

`.work/media/Win11_25H2_EnglishInternational_x64_v2.iso`, verified: ISO 9660 signature present,
volume label `CCCOMA_X64FRE_EN-GB_DV9` — Microsoft's consumer multi-edition x64 image, which
includes **Pro**. It sits in gitignored scratch; it is 7.9 GB and must never be committed.

**Two deliberate differences from the machine it replaces, both of which change something.**

**1. Consumer Pro, not Enterprise LTSC Evaluation.** The old guest was `TIMEBASED_EVAL` with a
hard 90-day expiry. An unactivated consumer Pro install has **no expiry at all** — it watermarks,
blocks personalisation and nags, but it does not stop. Since the decided rebuild cadence is
driven by Office's 30-day grace, the Windows clock was doing no useful work, and removing it
means one fewer way for the testbed to die silently. The evaluation route also needed a
registration form; this image did not.

**2. `EN-GB`, not `EN-US` — VERIFIED 2026-08-25, AND IT IS THE RIGHT IMAGE.** This entry used to
say "verify this before trusting any measurement", because English International was assumed to
be a mismatch that had crept in. It is not. The host was surveyed on 2026-08-25 and its effective
display language **is en-GB** — see the next section for the whole table and the command behind
each row. The mechanism is worth understanding rather than memorising: the host's first preferred
language is **en-NL**, English (Netherlands), and **Windows ships no MUI for en-NL**, so the
display language falls back to **en-GB**. That is why `Get-UICulture` reports en-GB on a machine
whose language list never mentions it, and it makes `CCCOMA_X64FRE_EN-GB_DV9` the *correct* base
image for a guest that is supposed to look like this host. Nothing to correct.


## The host configuration the guests match

**The guests are built to match the maintainer's own machine, deliberately.** Not a clean
en-US default, not a "sensible" configuration: that machine's configuration is where most of the
userbase sits, so it is what the live tier should be testing against. A testbed set up the tidy
way would be a testbed that cannot reproduce the bugs the userbase hits.

**Measured on the host (the maintainer's workstation) on 2026-08-25.** These are readings, not intentions — the command
behind each is in the last column so any of them can be checked rather than believed.

| Setting | Value | Read with |
| --- | --- | --- |
| OS | Windows 11 Pro, 10.0.26200 (25H2) | `Win32_OperatingSystem` |
| Base install language | en-US (`OSLanguage` 1033, `Locale` 0409) | `Win32_OperatingSystem` |
| MUI languages present | en-US, en-GB, nl-NL | `Win32_OperatingSystem.MUILanguages` |
| **Effective display language** | **en-GB** | `Get-UICulture` |
| **Preferred language list** | **en-NL** (English, Netherlands), then **nl-NL** | `Get-WinUserLanguageList` |
| **System locale** (non-Unicode / ANSI) | **en-US** | `Get-WinSystemLocale` |
| **User locale / formats** | **nl-NL** | `Get-Culture` |
| Date format | `d-M-yyyy` — 2026-08-25 renders `25-8-2026` | `Get-Culture` |
| Number format | decimal `,`, group `.` — `4000.5` renders `4.000,50` | `Get-Culture` |
| Currency / first day of week | `€` / Monday | `Get-Culture` |
| Home location | Netherlands, **GeoId 176** | `Get-WinHomeLocation` |
| **Keyboard, both languages** | KLID **`00020409`**, United States-International | input tips `2000:00020409` and `0413:00020409` |
| Time zone | **`W. Europe Standard Time`** (UTC+01:00 Amsterdam), DST on | `Get-TimeZone` |

**The en-NL line is the load-bearing one.** en-NL has no MUI, so the display language falls back
to en-GB — which is why the row above it says en-GB, and why English International is the right
image. It is also why the language list cannot live in the answer file: **en-NL is a transient
language**, handed an LCID out of the `0x2000` block at runtime (currently `2000`, but that is an
allocation, not an identity). `Testbed/guest/Complete-FirstLogon.ps1` sets it after the account
exists, and `Testbed/guest/autounattend.template.xml` says so where a reader will hit it.

**THE GUESTS WILL RENDER `4.000,50`, AND THAT IS THE POINT.** This project has been bitten by
locale once already: the remediation console printed `4.000` for four thousand on a Dutch-locale
machine, and was pinned to the invariant culture precisely because its output is compared across
machines. A nl-NL user locale reproduces exactly the conditions that found that, so the caution is
not "check whether the guest is safe" but **"the corpus, the assertions and every rendered payload
have to survive it"**. Anything that only passes on an en-US box is a defect on the maintainer's
machine too, and the testbed exists to say so before a user does.

Outlook's default folder names (`Inbox`, `Sent Items`, `Deleted Items`, `Junk Email`) are
identical between en-GB and en-US, so folder resolution is unaffected either way. What is still
not established, and is a question for whoever next runs the tier on a fresh guest, is whether any
assertion, corpus date parse or rendered payload is culture-sensitive in a way nobody has hit yet.
The guest is now the place that would show it.

### Office — the method, which was the actual unknown

The Office Deployment Tool (`setup.exe`) plus an XML configuration.

**WHERE IT ACTUALLY IS: `.work/office-odt/`.** This file used to say the Office media sat "in an
archive under the maintainer's Downloads". That was **wrong, and wrong in the dangerous
direction** — it named a volatile location as the home of a precondition. On 2026-08-23 everything
in that Downloads directory older than roughly five days was deleted with no warning and no
prompt, taking thirteen scratch directories with it. A runbook that points a rebuilder at
Downloads is a runbook that eventually points at nothing.

`.work/` is the repository's own gitignored scratch directory, and it is the **right** home for
this precisely because Downloads is volatile: it sits beside the checkout, it is visible to anyone
who clones and looks, nothing outside this project prunes it, and `.gitignore`'s `.work/` rule
keeps its contents — a product key among them — out of a public repository. That rule is what
makes staging here safe; confirm it with `git check-ignore -v .work/office-odt/` before adding
anything.

| File | What it is |
| --- | --- |
| `.work/office-odt/setup.exe` | The Office Deployment Tool. 7.2 MB, dated 2024-08-09. |
| `.work/office-odt/Workstation.xml` | The **maintainer's workstation** configuration. Carries product keys. |
| `.work/office-odt/Testbed.xml` | The **testbed** configuration, narrower — see below. Carries a product key. |

**THIS IS A PRECONDITION, NOT AN ARTEFACT.** Nothing in this repository regenerates it, and
`.work/` is scratch — a tidy-up, a fresh clone or a disk swap leaves the directory empty and
nothing announces it. **If `.work/office-odt/` is missing, re-stage it before step 4 of the
runbook:** download the Office Deployment Tool from Microsoft, extract its `setup.exe` there, and
recreate the configuration from the table below plus the product key, which lives with the
maintainer and nowhere else. The Windows ISO in `.work/media/` has exactly the same standing.

**The configuration files contain product keys and are therefore not reproduced here.** What the
**existing** guest was built with — `Workstation.xml`, the workstation configuration, because at
the time there was no other:

| Setting | Value |
| --- | --- |
| Product | `ProPlus2024Volume` (alongside Visio, Project and proofing tools, which the guest did not need) |
| Channel | `PerpetualVL2024` |
| Edition | 64-bit (`OfficeClientEdition="64"`) |
| Languages | `en-us`, `nl-nl`, `MatchOS` |
| Excluded apps | `Lync`, `OneDrive`, **`OutlookForWindows`** |
| Activation | `AUTOACTIVATE=1` |

**`ExcludeApp OutlookForWindows` is load-bearing, not cosmetic.** It suppresses the *new* Outlook.
Everything this project does goes through classic Outlook's COM object model, which the new
client does not provide.

**New guests use `Testbed.xml` instead.** The section below is what to install them with.

### The testbed configuration — `.work/office-odt/Testbed.xml`

**A testbed configuration is narrower than the maintainer's**, and as of 2026-09-15 it exists as
its own file rather than as an argument in this document. `Workstation.xml` installs Visio, Project
and proofing tools because it is a workstation configuration. A testbed wants `ProPlus2024Volume`
alone — Outlook is required, Word is worth keeping because HTML signatures are rendered through
it, and the rest is install time and disk for nothing.

**Install with it like this, on the guest:**

    .\setup.exe /configure Testbed.xml

**It carries a product key, so it lives in `.work/` and nowhere else.** Never under `Testbed/`,
never anywhere tracked. `.github/scripts/check-testbed-references.ps1` fails the build on a
credential-shaped literal under `Testbed/`, but do not rely on that as the guard — the file simply
does not belong in the repository at all.

**What is in it, so a rebuilder can reconstruct it without the key.** It is `Workstation.xml` with
the three extra products deleted; nothing else is changed except the two cosmetic identifiers in
the last row:

| | Value |
| --- | --- |
| Products | `ProPlus2024Volume` **only** — `VisioPro2024Volume`, `ProjectPro2024Volume` and `ProofingTools` removed |
| `PIDKEY` | the same volume key `Workstation.xml` carries for `ProPlus2024Volume`. **Not written down anywhere in this repository** |
| Channel | `PerpetualVL2024` |
| Edition | `OfficeClientEdition="64"` |
| Languages | `en-us`, `MatchOS`, `nl-nl` |
| Excluded apps | `Lync`, `OneDrive`, **`OutlookForWindows`** |
| Properties | `SharedComputerLicensing=0`, `FORCEAPPSHUTDOWN=TRUE`, `DeviceBasedLicensing=0`, `SCLCacheOverride=0`, `AUTOACTIVATE=1`, `PinIconsToTaskbar=FALSE` |
| Other elements | `<Updates Enabled="TRUE" />`, `<RemoveMSI />`, `<Display Level="Full" AcceptEULA="TRUE" />`, and the `AppSettings` block (company name, default save formats) |
| Cosmetic, and the only other difference | a fresh `Configuration ID` GUID, and an `Info Description` naming this as the testbed configuration. Neither affects the install; they exist so the two files cannot be mistaken for each other. |

**Why the product set is the ONLY difference.** This testbed's whole design principle is that the
guest matches the maintainer's machine — see "The host configuration the guests match" above —
because that is where the userbase sits. So every property, language and app setting is carried
over verbatim; deviating on any of them would build a guest that is tidy rather than
representative, and would make any difference between guest and host a suspect rather than a
finding. The extra *products* are exempt from that argument because nothing under test touches
Visio or Project.

**`ExcludeApp OutlookForWindows` must stay in whatever you reconstruct** — see above for why. A
guest that ends up with the new client is a guest the live tier cannot run on, and the failure
reads as Outlook automation being broken rather than as a wrong install.

## The licence clocks, and a correction worth reading

Both clocks were measured on the guest on 2026-08-24:

| | Channel | Remaining |
| --- | --- | --- |
| Windows | `TIMEBASED_EVAL` | ~82 days |
| Office | KMS client, **out-of-box grace** | ~16 days |

**The decision was to treat the VM as disposable and rebuild when a clock expires. That does not
work for Office as configured, and the arithmetic says why.** The guest was installed on
2026-08-09; 15.7 days of Office grace remained on 2026-08-24. That is a **30-day** out-of-box
grace begun at install — not a 90-day one. So a rebuild resets Office to 30 days, while Windows
resets to 90. **Office, not Windows, is the binding constraint, and it binds roughly monthly.**

**DECIDED 2026-08-24: accept the monthly rebuild.** The testbed is disposable by design and a
30-day cadence is the price of that stance. Not chosen, and worth knowing why they were on the
table: making a KMS host reachable so `AUTOACTIVATE=1` succeeds would remove the clock entirely
but depends on guest networking nobody has verified; licensing the guest another way spends a
licence on a machine meant to be thrown away.

Since Windows resets to 90 days and Office to 30, **the rebuild cadence is Office's**. Windows
never becomes the reason to rebuild.

**A cadence that depends on remembering gets skipped exactly once, and then the tier stops with
no visible cause** - a KMS client past grace drops Office into reduced functionality, on the
machine whose only purpose is driving Outlook. So the deadline is checked where it bites: the
**live tier's own preflight** refuses to run when the guest's Office licence is nearly out of
grace, instead of letting the run produce failures that look like anything except a licence.
That is the right home because it fires exactly when it matters and nobody has to remember
anything; a release-time check would not, since releases can be further apart than 30 days.
Tracked in `TODO.md`.

## The rule

**Never destroy a working testbed before the replacement runs.**

Build the new machine alongside the old one, prove it, and only then remove the old. The overlap
costs disk; the alternative cost, on a machine with no staged media, is the testbed itself. This
is not hypothetical caution — it is what the survey on 2026-08-24 prevented.
