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
| Office LTSC 2021 - for question 223 only | The same Office Deployment Tool, `ProPlus2021Volume`, channel `PerpetualVL2021`, pinned to version **16.0.14334.21116** (the maintainer's own), x64, en-us, no product key | **STAGED 2026-12-26** on the maintainer's words that day ("Try it on my office version and the vm's office versions now and report back."): `.work/office-odt/ltsc2021-16.0.14334.21116/` (gitignored, 2.29 GB), made there by `setup.exe /download Download2021.xml`; every cabinet and catalogue signed by Microsoft Corporation. Installed offline over Office LTSC 2024 in a checkpoint of its own on the clone `OutlookAI-Unindexed3`, `CP-18B-OFFICE2021`, for its grace period only: question 223's measurements and the live runs of what was built from them (runbook 4.19). No standing test machine has it. |
| .NET SDK | The .NET 11 SDK, and a .NET 10 SDK beside it, **win-x64**, as `.exe` installers | **STAGED 2026-11-18** (Q172): `.work/media/dotnet-sdk-11.0.100-win-x64.exe` (236,244,816 bytes) and `.work/media/dotnet-sdk-10.0.404-win-x64.exe` (218,476,784 bytes), gitignored, each SHA-512 **matched against Microsoft's published hash**. The checkpoints made before that day hold `.work/media/dotnet-sdk-10.0.401-win-x64.exe` (215,437,248 bytes, staged 2026-09-17), kept for the branches whose runners still name them. They are what let a guest run `dotnet test` at all - see "The .NET SDK" below for the versions, the sources and the hashes. |
| Mail sink | Inbucket **3.1.1**, the Windows x64 release zip | **STAGED 2026-09-24**: `.work/media/inbucket_3.1.1_windows_amd64.zip` (11,444,052 bytes, gitignored), SHA-256 **matched three ways** - the maintainers' own checksums file, GitHub's asset digest, and the file itself. The one third-party program on the guests, by the maintainer's decision - see "The mail sink" below. `Testbed/host/Get-MailSinkMedia.ps1` stages it. |
| VSTO runtime | `vstor_redist.exe` 10.0.60917.00, the Visual Studio 2010 Tools for Office runtime redistributable — **the same file every release compiles into its installer** | **Declared 2026-09-24; its home is `.work/media/vstor_redist.exe`.** On this machine an identical copy (same SHA-256, Microsoft-signed) sits at `Redist/vstor_redist.exe`, where a local release build expects it, and that is what the first host builds used. See "The add-in" below. |
| RegisterAI | `RegisterAI.exe` **1.0.1**, the maintainer's own registrar, which setup, the add-in and OutlookAI Settings run to keep the mail server registered in the AI apps on the PC (Q246, Q250, Q252) - **every release carries it** | **Declared 2026-12-15, at 1.0.1 since 2026-12-28; its home is `.work/media/RegisterAI.exe`** (3,994,624 bytes, gitignored), SHA-256 **matched three ways** - its release's own `SHA256SUMS`, GitHub's asset digest, and the file itself. A build that carries the mail server - every release, and a testbed build with `-WithServer` - refuses without it. See "RegisterAI" below. |

### Windows — staged, and it is NOT the edition the old guest ran

`.work/media/Win11_25H2_EnglishInternational_x64_v2.iso`, verified: ISO 9660 signature present,
volume label `CCCOMA_X64FRE_EN-GB_DV9` — Microsoft's consumer multi-edition x64 image, which
includes **Pro**. It sits in gitignored scratch; it is 7.9 GB and must never be committed.

**Two deliberate differences from the machine it replaces, both of which change something.**

**1. Consumer Pro, not Enterprise LTSC Evaluation.** The old guest was `TIMEBASED_EVAL` with a
hard 90-day expiry (*noted 2026-09-27: the old guest is the original one, `OutlookAI-TestVM`, the
one the published measurements were taken on. This file's first version recorded it on 2026-08-24
as Windows 11 Enterprise LTSC Evaluation, build 26100, a `TIMEBASED_EVAL` channel install with a
90-day clock (`7cceb1d`); the build number was lost when this section was rewritten for the staged
image that afternoon (`9a627fa`), and is put back here. The licence clocks below were measured on
it the same day. `Testbed/README.md` section 6 item 2 had all of this as unknown; it now points
here. Noted 2026-10-03: that guest was retired and deleted that day, Q105 (a)*). An unactivated
consumer Pro install has **no expiry at all** — it watermarks,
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
the time there was no other (*noted 2026-09-27: "existing" is the original guest, `OutlookAI-TestVM`,
the one the published measurements were taken on - the only guest when this was written, on
2026-08-24, and retired and deleted on 2026-10-03. `Testbed/README.md` section 6 item 3 had it as
unrecorded; it now points here*):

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
never anywhere tracked. `Tools/Checks/check-testbed-references.ps1` fails the build on a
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
| Other elements | **`<Updates Enabled="FALSE" />`**, `<RemoveMSI />`, **`<Display Level="None" AcceptEULA="TRUE" />`**, and the `AppSettings` block (company name, default save formats) |
| Cosmetic, and the only other difference | a fresh `Configuration ID` GUID, and an `Info Description` naming this as the testbed configuration. Neither affects the install; they exist so the two files cannot be mistaken for each other. |

**TWO elements deliberately do NOT match the maintainer's file, corrected 2026-09-15 while
actually building a guest. Both were carried over verbatim and both are wrong for a testbed:**

* **`Display Level` was `Full`.** That puts the Office installer's UI on the guest, which defeats
  an unattended build outright — somebody has to be watching a console. `None` with
  `AcceptEULA="TRUE"` is the only setting compatible with the rest of this machine being built by
  script.
* **`Updates` was `Enabled="TRUE"`.** The runbook is explicit in section 2.2: *"Pin the update
  channel. An Office auto-update invalidates the Office checkpoint silently."* A testbed whose
  Office moves underneath its own checkpoints cannot be rebuilt to a known state, and the failure
  is silent — `CP-04-OFFICE-GOLD` stops meaning what it says with nothing to announce it.

**These are the exception that shows where the matching principle stops.** It governs what the
guest *is* — locale, languages, bitness, app settings — not how it is *built* or how it is kept
still. Deviating on a rendering or licensing property would make a guest that is tidy rather than
representative; deviating on the installer's display level makes no difference to any behaviour
under test, and pinning updates is what makes the guest reproducible at all.

**Why the product set is otherwise the ONLY difference.** This testbed's whole design principle is
that the guest matches the maintainer's machine — see "The host configuration the guests match"
above — because that is where the userbase sits. So every property, language and app setting is
carried over verbatim; deviating on any of them would build a guest that is tidy rather than
representative, and would make any difference between guest and host a suspect rather than a
finding. The extra *products* are exempt from that argument because nothing under test touches
Visio or Project.

**`ExcludeApp OutlookForWindows` must stay in whatever you reconstruct** — see above for why. A
guest that ends up with the new client is a guest the live tier cannot run on, and the failure
reads as Outlook automation being broken rather than as a wrong install.

## The .NET SDK — the precondition the live tier has been blocked on

**A guest cannot run the live tier without one, and until 2026-09-17 nothing in this repository
said so in a place a rebuilder would hit.** `Testbed/README.md` question 13 records the shape of
it: everything ever measured on a guest was driven by `Testbed/guest/Invoke-GuestMeasure.ps1`
talking raw stdio to the server, never by `dotnet test` — "which the guest cannot run, having no
SDK". The live tier is an xUnit suite and `dotnet test` is the only supported way to start it,
because the safety machinery — the per-store count tripwire, the `StoreWriteAllowlist`, the
signature-directory snapshot, the zero-artifact sweep — lives in **xUnit fixtures**. Any other
launcher runs the tier with its guards absent, against a real mailbox. That is worse than not
running it, and it is why the answer is an SDK on the guest rather than a cleverer runner.

**This is media, not a dependency.** The repository's `## Dependencies` rule in `AGENTS.md`
forbids "anything a rebuilder would have to download and install beyond the media
`Testbed/MEDIA.md` already names as preconditions" — so naming it here is exactly the mechanism
that rule points at, the same one the Windows ISO, the Office Deployment Tool and the mail sink
package already use. Microsoft's own SDK, free, no licence key, no third-party component.

### Since 2026-11-18: the .NET 11 SDK, and the .NET 10 SDK beside it (Q172)

The maintainer moved OutlookAI to .NET 11 on 2026-11-18 (Q172), so every checkpoint a runner restores
from then on holds the .NET 11 SDK, and the build VMs and `OutlookAI-Exchange` a .NET 10 SDK beside it,
so that a branch still on .NET 10 keeps building there.

| | .NET 11 | .NET 10, beside it |
| --- | --- | --- |
| Pinned version | **11.0.100** - what the host runs, read with `dotnet --list-sdks` on 2026-11-18 | **10.0.404** |
| Release | .NET 11.0.0, 2026-11-10 | .NET 10.0.15, the same day |
| File | `dotnet-sdk-11.0.100-win-x64.exe` - **236,244,816 bytes** | `dotnet-sdk-10.0.404-win-x64.exe` - **218,476,784 bytes** |
| Staged at | `.work/media/` on the host, beside the 10.0.401 installer | the same |
| Recorded hash (SHA-512) | `9777f9c9b8ea136a3aa5284f6bd33b0f1b3133fbc96d05d5c725683ccc101bc2fb2830c4182e199ec236c61a5e703a77b05770dcf3c881552ef77c7ada0584ff` | `c86b0aeb8c5ce0cd6dd290fb2b10bb112302d849d05cbcbcbc0ed4e5a15f66d1376e05bc77910bf66580d6a779390ec863e2bd6e51e7e21880d587b8b30c7b08` |
| Hash provenance | **Matched against Microsoft's own published value**: `https://builds.dotnet.microsoft.com/dotnet/release-metadata/11.0/releases.json`, release **11.0.0**, `sdk.files[]`, the entry named `dotnet-sdk-win-x64.exe` (the metadata names it without the version, as below) | `https://builds.dotnet.microsoft.com/dotnet/release-metadata/10.0/releases.json`, release **10.0.15**, `sdks[]` 10.0.404, the same entry name |
| Signature | Authenticode valid, `CN=.NET, O=Microsoft Corporation`, a certificate valid from 2026-04-16 - before every frozen guest's clock | the same certificate |
| On | the build VMs' `CP-04-SDK11-TEST-READY-UTC`, the Outlook guests' new frozen checkpoints, `OutlookAI-Exchange` | the build VMs' `CP-04-SDK11-TEST-READY-UTC` and `OutlookAI-Exchange` - not the frozen guests (below) |
| Installed with | `Testbed/guest/Install-DotnetSdk.ps1`, whose defaults name it: `-ExpectedSha512 <hash> -Execute` | the same script, `-InstallerPath <it> -ExpectedSdkVersionPrefix 10.0.404 -ExpectedSha512 <hash> -Execute` - an exact prefix, because the 10.0.401 already there satisfies `10.` |

**Why 10.0.404, and not the 10.0.401 the older checkpoints hold.** This repository has no
`global.json`, so `dotnet` builds with the newest SDK it has: where SDK 11 is installed, a .NET 10
branch is built by SDK 11, as it is on the host. SDK 11.0.100 builds a `net10.0` project against
.NET 10's **10.0.15** targeting packs - its `Microsoft.NETCoreSdk.BundledVersions.props` says
`TargetingPackVersion="10.0.15"`, and the apphost pack the same - and downloads them from NuGet when
they are not installed. The host has them; a guest has no network, and SDK 10.0.401 carries 10.0.12.
Restored on the host with no packs to find, the main branch asks for exactly four, each 10.0.15:
`Microsoft.NETCore.App.Ref`, `Microsoft.NETCore.App.Host.win-x64`, `Microsoft.WindowsDesktop.App.Ref`
and `Microsoft.AspNetCore.App.Ref` (measured 2026-11-18). SDK 10.0.404 is the .NET 10 SDK of the same
release day and installs exactly those. It replaces 10.0.401 in place, as an SDK of the same feature
band does: on `OutlookAI-Build3` `dotnet --list-sdks` read `10.0.404` and `11.0.100` afterwards, and
SDK 11 built the .NET 10 suite there offline (`Docs/live-tier-on-the-vm.md` section 4.12).

**Why the frozen guests have SDK 11 and no 10.0.404.** A frozen guest's instant moves by every minute
between the restore and the checkpoint taken after it (`Docs/live-tier-on-the-vm.md` section 4.5), and
the indexed guest's frontier margin leaves 6 minutes 49 seconds. On `OutlookAI-Build3`, under the
morning's load, the 10.0.404 installer took 7 minutes 5 seconds - an upgrade, removing 10.0.401's
packages first - and the 11.0.100 one 3 minutes 2 seconds. So the new frozen checkpoints hold 10.0.401
beside 11.0.100 and build .NET 11 branches only: there a .NET 10 branch, built by SDK 11, would ask for
the 10.0.15 packs and fail its restore offline. So the live runner moved to them in the commit that
moved the code to .NET 11, and a branch still on .NET 10 keeps the runner that restores the old ones.

### Until 2026-11-18: SDK 10.0.401, and why

*The SDK of every checkpoint made before 2026-11-18 (Q172), kept for the branches whose runners still
name those checkpoints. What follows is how it was chosen, and the reasoning still holds: pin the
guests to the host's SDK.*

| | Value |
| --- | --- |
| Product | **.NET SDK 10**, Windows, **x64** |
| Pinned version | **10.0.401** — what the host runs, read with `dotnet --list-sdks` on 2026-09-17 |
| File | `dotnet-sdk-10.0.401-win-x64.exe` — **215,437,248 bytes exactly** (the earlier ~250 MB was an estimate; it is ~205 MiB) |
| Where it comes from | Microsoft's .NET 10 download page, the win-x64 **Installer** under SDK. Not a zip, not `dotnet-install.ps1` (that one downloads, and the guest has no network). |
| Staged at | `.work/media/dotnet-sdk-10.0.401-win-x64.exe` on the host — beside the Windows ISO, for the reason the Office section gives about volatile directories |
| Verified by | **SHA-512**, which is what Microsoft publishes for .NET installers. `Testbed/host/Publish-LiveTierPayload.ps1` prints the hash of the file you staged; compare it against Microsoft's before recording it here. |
| Recorded hash | `f0d8f8e7ec24efb05172a65dd80c4a9b1ef17efcebdbf0f57c15f436eea417960a7eeb6726c473a042373d6a8b94ac1adc7d680decbf7d2c45fa5c5662d62265` |
| Hash provenance | **Matched against Microsoft's own published value**, not merely computed from the file received. Taken from `https://builds.dotnet.microsoft.com/dotnet/release-metadata/10.0/releases.json`, release **10.0.12**, `sdk.files[]`. **The file is named `dotnet-sdk-win-x64.exe` in that metadata - WITHOUT the version** - so a lookup keyed on the download's filename finds nothing and silently reports "not found", which is exactly what happened on the first attempt. |
| Installed with | `Testbed/guest/Install-DotnetSdk.ps1`, which runs it `/install /quiet /norestart` |

**Why 10, and whether a newer one would do.** Every project under `McpServer/` targets
`net10.0-windows`. `OutlookAI.Core` additionally targets `net48`, and that needs **no** separate
install: `McpServer/OutlookAI.Core/OutlookAI.Core.csproj` carries
`Microsoft.NETFramework.ReferenceAssemblies`, which is a NuGet package and travels in the offline
feed below — the csproj says as much, "lets `dotnet build` compile the net48 target without a
Visual Studio install". **There is no `global.json` anywhere in this repository**, so nothing
pins a feature band (the CI that asked `actions/setup-dotnet` for a floating `10.0.x` was removed
on 2026-10-03). So any .NET 10 SDK would compile the suite, and a .NET 11 SDK almost certainly
would too.

**Pin it to the host's version anyway.** The host is the machine that publishes the payload the
guest measures with, and one toolchain across both is one fewer difference to suspect when a
guest behaves unlike the host. That is the same argument this file makes about locale, and the
same one the Office version-gap section makes in reverse when it accepts a 3,598-build gap *and
writes it down as a known limit*. Bump this row when the host is bumped; do not let the guest
drift ahead of it by accident.

**x64 is not optional.** Both the server and the test project set `PlatformTarget x64`, and the
index tier reads the `Search.CollatorDSO` OLE DB provider, which has no 32-bit story here. The
`-Verify` in the guest script reads the RID out of `dotnet --info` and refuses anything else.

### The hash WAS deliberately blank, and is now filled - the reasoning is kept

> **FILLED 2026-09-17.** The installer is staged and its SHA-512 is in the table above, matched
> against Microsoft's published value rather than merely computed from what arrived. The argument
> below is kept because it is why the parameter stays **mandatory and undefaulted** in
> `Install-DotnetSdk.ps1`: a hash that travels with the thing it checks proves nothing, and a
> rebuilder staging a different build must be made to look the number up rather than inherit it.


`Testbed/guest/Install-MailSink.ps1` carries a default SHA-256 taken from a published manifest
and says honestly that it has never been compared against a downloaded file. **This entry carries
no hash at all**, because the agent that wrote it could neither stage nor download the installer,
and a number nobody has compared against anything is worse than an empty field — it reads as
verified.

So the guest script has **no default and refuses without one**:

    .\Install-DotnetSdk.ps1 -ExpectedSha512 <hash> -Execute

**Fill this in on the first real run.** Stage the installer, run
`Testbed/host/Publish-LiveTierPayload.ps1` (it prints the SHA-512 of the staged file), compare
that against the checksum Microsoft publishes beside the download, and write the value into the
table above. From then on it is a one-line check rather than a piece of work.

### The other two halves, which an SDK alone does not buy

**A guest with an SDK still cannot run `dotnet test`.** It also needs the source — the suite is
built from source, there is no prebuilt test assembly — and it needs **54 NuGet packages, ~76 MB**
(counted from the host's restore graph on 2026-09-17), on a machine with no route to nuget.org.
`Testbed/host/Publish-LiveTierPayload.ps1` stages both:

| Artefact | Guest path | What it is |
| --- | --- | --- |
| `Source.zip` | `C:\OutlookAI-Q5\src` | `git archive` of a named commit. Built from a commit, not the working tree, so a payload is reproducible and carries no stale `obj/`. |
| `NuGet.zip` | `C:\OutlookAI-Q5\nuget-offline` | A flat folder feed of every `.nupkg` the restore graph names. The script re-restores the whole suite through a config that clears every other source, so a feed that is short of a package fails on the **host**, where the fix is a minute. |

**Those two are ARTEFACTS, not media** — a script regenerates them from this repository, which is
the distinction this file draws everywhere else. They are listed here because they are
preconditions for the same act, and because a reader who stages only the SDK will get the guest
script's `SDK-ONLY` verdict and should know in advance what it means.

**One thing the payload cannot carry:**
`McpServer/OutlookAI.McpServer.Tests/live-fixtures/live-test-settings.json`. It is gitignored
because it names real stores and this repository is public, so each guest needs its own.
`Testbed/live-test-settings.example.json` is the committed shape. Without it the tier has no
write allowlist, which is a refusal rather than a pass — by design. **For a guest it is rendered,
not written**: `Testbed/host/New-LiveTestSettings.ps1` builds it from the guest's section of
`Testbed/testbed.json` once that guest's store names have been read off it, and prints the
`Copy-ToGuest.ps1` line that lands it.

### Installing it, and where in the build order it goes

    pwsh -File Testbed/host/Publish-LiveTierPayload.ps1
    pwsh -File Testbed/host/Copy-ToGuest.ps1 -VMName <guest> -Path .work\media\dotnet-sdk-10.0.404-win-x64.exe -Destination C:\OutlookAI-Q5\media\dotnet-sdk-10.0.404-win-x64.exe
    pwsh -File Testbed/host/Copy-ToGuest.ps1 -VMName <guest> -Path .work\media\dotnet-sdk-11.0.100-win-x64.exe -Destination C:\OutlookAI-Q5\media\dotnet-sdk-11.0.100-win-x64.exe
    pwsh -File Testbed/host/Copy-ToGuest.ps1 -VMName <guest> -Path .work\testbed-livetier-payload\Source.zip -Destination C:\OutlookAI-Q5\Source.zip
    pwsh -File Testbed/host/Copy-ToGuest.ps1 -VMName <guest> -Path .work\testbed-livetier-payload\NuGet.zip  -Destination C:\OutlookAI-Q5\NuGet.zip

then on the guest, elevated — **PowerShell Direct is fine for this, and only for this**: an SDK
install touches no COM and no Outlook, so it does not need
`Testbed/guest/Register-InteractiveTask.ps1`. The `dotnet test` that follows *does*, because
Outlook cannot finish starting in session 0.

    Expand-Archive C:\OutlookAI-Q5\Source.zip -DestinationPath C:\OutlookAI-Q5\src            -Force
    Expand-Archive C:\OutlookAI-Q5\NuGet.zip  -DestinationPath C:\OutlookAI-Q5\nuget-offline  -Force
    .\Install-DotnetSdk.ps1 -InstallerPath C:\OutlookAI-Q5\media\dotnet-sdk-10.0.404-win-x64.exe -ExpectedSdkVersionPrefix 10.0.404 -ExpectedSha512 <its hash> -Execute
    .\Install-DotnetSdk.ps1 -ExpectedSha512 <11.0.100's hash> -Execute

The .NET 10 SDK first: the second run's verify builds the staged suite with SDK 11, and a .NET 10
suite needs 10.0.404's packs for that. A frozen guest gets the second line alone (above).
**Copying the installers over PowerShell Direct is slow** - 434 MB took 142 s on
`OutlookAI-Build3` on 2026-11-18, about 3 MB/s with the host busy. Where time matters, put them on a
disc image and attach it: `oscdimg -u1 -udfver102 -l<label> <folder> <image>.iso` (the same tool as the
answer volume), `Set-VMDvdDrive -VMName <vm> -ControllerNumber 0 -ControllerLocation 1 -Path <image>.iso`
on the running guest, run or copy from its drive, and eject it (`-Path $null`) before any checkpoint.

**Budget ~2.5 GB on the guest's C:** — roughly 900 MB installed SDK, ~300 MB extracted package
cache, and a Release build of the suite on top.

**Take the checkpoint after this, not before.** An SDK, a machine `PATH` edit and a package cache
are a real change to the machine, and the whole point of the checkpoint discipline in
`Testbed/README.md` is that a named checkpoint describes a state somebody can return to.

**Neither script has ever been run.** Both carry the banner saying so. Replace those banners with
what actually happened the first time either of them runs on a guest.

## The mail sink - Inbucket, the one third-party program the guests run

**Decided 2026-09-24, and it is a deliberate exception to a standing rule.** `AGENTS.md`'s
`## Dependencies` section says no external applications, ever. The maintainer set that aside for
exactly this job: asked to put a loopback mail sink on the guests, they asked for "a simple ready
made open source tool" rather than one written here - "try to keep it as simple as possible" - and
confirmed the carve-out for this tool (Q71). It is one program, on the test guests only. Nothing in
the product, the add-in installer or the build depends on it, and nothing is fetched at install
time: it is media, staged and hash-pinned like everything else in this file.

**Why a sink at all** is `Docs/live-tier-on-the-vm.md` section 1.4: thirteen live methods put mail
on the wire and need it to arrive back in the hub store's Inbox, and one of them - the product's own
two-step `send` - cannot be replaced by seeding. The guests have no network, so the transport is a
server on `127.0.0.1` that accepts what Outlook submits and hands it back over POP3.

**What the rule's spirit still asks, and how this meets it:**

| The rule's spirit | Inbucket 3.1.1 |
| --- | --- |
| Free, open source, a permissive licence | **MIT** - the `LICENSE` in the zip: "Copyright (c) 2012 James Hillyerd" |
| No licence key, no account | none; it is configured entirely by environment variables |
| No telemetry, no update check | none found. The server makes no outbound connection: in its source, HTTP requests appear only in the separate REST **client** library and in the web UI calling its own API. [SOURCE, tag `v3.1.1`] |
| Nothing fetched on the guest | the release zip is staged on the host and copied in |
| Pinned by a hash its maintainers publish | `inbucket_3.1.1_checksums.txt`, attached to the release by the maintainers' own release pipeline (goreleaser) |
| No runtime to install | a single static Go binary |

### Which version, and where it comes from

| | Value |
| --- | --- |
| Product | **Inbucket** - a disposable-mail server: SMTP in; POP3, a web UI and a REST API out. `github.com/inbucket/inbucket` |
| Pinned version | **3.1.1** - tag `v3.1.1`, released 2025-12-06, the newest release on 2026-09-24 |
| File | `inbucket_3.1.1_windows_amd64.zip` - **11,444,052 bytes** |
| Contents | one folder, `inbucket_3.1.1_windows_amd64\`, 83 entries: `inbucket.exe` (13,698,560 bytes; an x64 **console** program; **not Authenticode-signed**), the web UI under `ui\`, licence, readme, changelog and sample scripts |
| Where it comes from | `https://github.com/inbucket/inbucket/releases/download/v3.1.1/inbucket_3.1.1_windows_amd64.zip` |
| Staged at | `.work/media/inbucket_3.1.1_windows_amd64.zip` on the host, beside the Windows ISO and the SDK, by `Testbed/host/Get-MailSinkMedia.ps1` |
| Verified by | **SHA-256** |
| Recorded hash | `232fb49c92f88505be1feceb4be90b70ca59bb7853216dee7c8b2814c85235d0` |
| Hash provenance | **Three-way match, 2026-09-24**: (1) the line for this zip in `inbucket_3.1.1_checksums.txt`, the checksums file the maintainers attach to the release; (2) GitHub's asset `digest` in the release API; (3) the SHA-256 of the file as downloaded. |
| For reference | `inbucket.exe` inside it: SHA-256 `bdf60308d21037fbeec5fe40287b045d16d5450ebb668b18613fbe072309172c`. `Install-MailSink.ps1` logs this after unpacking; it is not a pin. |
| Installed with | `Testbed/guest/Install-MailSink.ps1 -ExpectedSha256 <recorded hash> -Execute` |

**What the checksum proves, and what it does not.** The checksums file is not signed and is served
from the same release page as the zip, so it proves provenance exactly as far as that page does -
the standing of Microsoft's `releases.json` for the SDK above, no more. The recorded value adds the
other direction: a release re-uploaded after 2026-09-24 still matches its own checksums file and no
longer matches this table, and `Get-MailSinkMedia.ps1` refuses it for exactly that reason.

**The recorded hash lives in two places, and they must agree:** this table, and the
`$RecordedSha256` lookup in `Testbed/host/Get-MailSinkMedia.ps1`, whose every run fails when they
do not. The guest script carries none, for the reason the SDK section gives - a number that
travels inside the script it checks is a number nobody looks up.

**Why not a newer build, and when to move.** Pin, and move deliberately: a sink whose behaviour
changes under the tier is the same class of problem as an Office update invalidating a checkpoint.
To move, stage the new release with `Get-MailSinkMedia.ps1 -Version <v> -ExpectedSha256 <its hash
from the maintainers' checksums file>`, record the hash here and in that script, and re-run the guest
install and its `-Verify`, which exists to catch a behaviour change before the tier does.

### Why Inbucket, and not Mailpit or smtp4dev

All three were read at the source, at the release that would be pinned. The deciding facts are two,
and neither is a matter of taste - the full comparison is `Docs/live-tier-on-the-vm.md` section 2.7:

* **The password.** On an unattended guest an Outlook logon prompt is a hang, and the tier's POP3
  account stores no password. Inbucket's POP3 accepts any password **including none**; Mailpit
  refuses an empty one and closes the connection, and keeps POP3 switched off until a login is
  configured; smtp4dev refuses an empty one.
* **Two accounts.** Mailpit and smtp4dev show every message to every POP3 login, so with the dummy
  and the identity account both polling, whichever polls first takes the other's mail. Inbucket
  files each message under the recipient's local part and a login reads only its own mailbox.

Inbucket is also the only one of the three whose maintainers publish a checksums file.

### Staging it, installing it, and where it goes in the build

    pwsh -File Testbed/host/Get-MailSinkMedia.ps1 -Execute
    pwsh -File Testbed/host/Copy-ToGuest.ps1 -VMName <guest> -Path .work\media\inbucket_3.1.1_windows_amd64.zip -Destination C:\OutlookAI-Q5\media\inbucket_3.1.1_windows_amd64.zip
    pwsh -File Testbed/host/Copy-ToGuest.ps1 -VMName <guest> -Path Testbed\guest\Install-MailSink.ps1 -Destination C:\OutlookAI-Q5\Install-MailSink.ps1

then on the guest, elevated - **PowerShell Direct is fine for this**: installing the sink touches
no COM and no Outlook:

    C:\OutlookAI-Q5\Install-MailSink.ps1 -ExpectedSha256 232fb49c92f88505be1feceb4be90b70ca59bb7853216dee7c8b2814c85235d0 -Execute

It goes in `Testbed/README.md` section 1 **step 7, before the tier profile**, so Outlook's very
first send/receive finds something listening. It needs nothing from Office and could go earlier.
**Budget ~30 MB on the guest's C:.** **Take the checkpoint after `-Verify` reports `SINK-READY`**,
not before: a scheduled task, a launcher and a mail store are a real change to the machine.

**Neither script has run on a guest.** `Install-MailSink.ps1`'s banner says so and lists what its
`-SelfTest` covers on the host; replace it with what actually happened the first time `-Execute`
runs.

## The add-in — one piece of media, and the toolchain the host builds it with

**Two live tests read state only the OutlookAI add-in writes, the first time it runs inside
Outlook**, and the script-built guests had no add-in, so both failed there rather than skipping.
The fix is a build step (`Testbed/README.md` section 1, steps 5b and 7c): `Testbed/host/Publish-AddInPayload.ps1`
builds the add-in from a named commit and packages it with the product's own installer, and
`Testbed/guest/Install-OutlookAIAddIn.ps1` installs it and trusts it (`-Phase Install`, elevated), then
starts Outlook once NOT elevated and proves the state the tests read (`-Phase FirstRun`). The installer it produces is an **artefact** - a script regenerates it from this repository.
What it needs that no script can produce is below.

### Media: the VSTO runtime redistributable

| | Value |
| --- | --- |
| Product | Visual Studio 2010 Tools for Office Runtime, redistributable |
| File | `vstor_redist.exe`, version **10.0.60917.00**, **41,828,424 bytes** |
| SHA-256 | `CFE1A40BBE4A50022DB2164ABDB0154984E2CECB761A23CDC81CB5754F6E0A18` |
| Where it comes from | `https://download.microsoft.com/download/5/d/2/5d24f8f8-efbb-4b63-aa33-3785e3104713/vstor_redist.exe` - the versioned Download Center path every release fetched until 2026-10-03, never the `aka.ms` alias that once started serving a web page |
| Hash provenance | **The same pin every release enforces**: `Testbed/host/Publish-AddInPayload.ps1` holds it and builds every release (`Tools/Publish-Release.ps1`); until 2026-10-03 the release workflow also compared it against Microsoft's download on every release. Verified again on this host 2026-09-24: hash and length match, Authenticode `Valid`, signed by Microsoft Corporation |
| Staged at | `.work/media/vstor_redist.exe` on the host - beside the SDK. **On this host an identical copy sits at `Redist/vstor_redist.exe`**, where a local release build expects it; the first builds used that one with `-VstoRuntimePath` |
| Guest path | `C:\OutlookAI-Q5\media\vstor_redist.exe` |
| Installed with | `Testbed/guest/Install-OutlookAIAddIn.ps1 -Phase Install -Execute`, which runs it `/q /norestart` - `Installer.iss`'s own switches |

**This is not a new dependency - the product already ships it.** Every release compiles it into its
installer, and the testbed needs the file on disk for two reasons of its own:

* **The host needs it to compile the installer.** `Installer.iss` names `Redist\vstor_redist.exe`
  with no `skipifsourcedoesntexist`, deliberately, so a missing file breaks the compile.
* **The guest needs it installed separately**, because `Installer.iss` installs prerequisites only
  `if not WizardSilent` - and a silent install is the only kind an unattended guest can run.

**Its hash has a default in the guest script, unlike the SDK's**, and the difference is the one
drawn under "The hash WAS deliberately blank" above: that hash had been compared against nothing,
while this one is compared against Microsoft's own download by every release run.

**Whether Office already brings a VSTO runtime is NOT established for these guests.** Microsoft
documents that Office 2013 and later install the runtime's loader and its .NET 4 extensions when
.NET 4 is present, but not which version or whether they register `VSTO Runtime Setup\v4R` - the key
`Installer.iss` checks. So the guest script installs the pinned file unless `v4R` already reports
10.0.60917 or newer, which makes both guests converge on one runtime whatever Office brought.

### The host's toolchain for it — not media, but a precondition of the build

| | On this host (measured 2026-09-24) | Why |
| --- | --- | --- |
| Visual Studio with the **Office/SharePoint development workload** (`Microsoft.VisualStudio.Workload.Office`) | Visual Studio 2026 Community 18.10, MSBuild 18.10.1.42706; the VSTO targets at `MSBuild\Microsoft\VisualStudio\v18.0\OfficeTools` | The only thing that carries the VSTO build targets. GitHub's hosted VS 2026 image dropped them, which is why the release workflow pinned `windows-2022` until it was removed (2026-10-03); a VS 2026 **with the workload installed** builds the add-in - measured, three times |
| **Inno Setup 6** (`ISCC.exe`) | per-user, `%LOCALAPPDATA%\Programs\Inno Setup 6` | Compiles `Installer.iss` - the product's own installer, what every release is built with |
| A signing certificate | **none needed** | The build signs with a throwaway self-signed key made for that build and deleted, private key included, before the script ends. No secret is involved |

Both tools are the project's existing release toolchain, not testbed additions: a machine without
them cannot produce a release either. They are named here so a rebuilder knows before starting.
**Accepted by the maintainer as host preconditions of a testbed rebuild, 2026-09-27 (Q82, option
(a))** - only a build from the commit under test exercises the add-in and the server together.

**The build must never register the add-in on the host, and a plain one does.** The VSTO build
targets write `HKCU\Software\Microsoft\Office\Outlook\Addins\OutlookAI` to point at the build output
and a VSTO trust entry beside it - on the maintainer's workstation, that repoints his own Outlook.
`Testbed/host/Publish-AddInPayload.ps1` builds with three guards against it and fails if the host
changed; its banner says what they are and what three runs measured.

### Installing it

    pwsh -File Testbed/host/Publish-AddInPayload.ps1
    pwsh -File Testbed/host/Copy-ToGuest.ps1 -VMName <guest> -Path .work\testbed-addin-payload\AddIn.zip -Destination C:\OutlookAI-Q5\AddIn.zip
    pwsh -File Testbed/host/Copy-ToGuest.ps1 -VMName <guest> -Path .work\media\vstor_redist.exe -Destination C:\OutlookAI-Q5\media\vstor_redist.exe

then on the guest - the unpacking over PowerShell Direct, both phases **through the interactive
task**: the install at its default run level, which is elevated, and the first run - which starts
Outlook, and must not be elevated - at `-RunLevel Limited` (Q100, 2026-10-03; on the unindexed guest
only once its index exclusion is in place, `Testbed/README.md` section 1 step 7b):

    Expand-Archive C:\OutlookAI-Q5\AddIn.zip -DestinationPath C:\OutlookAI-Q5\addin -Force
    .\Register-InteractiveTask.ps1 -Script "& 'C:\OutlookAI-Q5\Install-OutlookAIAddIn.ps1' -Phase Install -Execute"
    .\Register-InteractiveTask.ps1 -RunLevel Limited -Script "& 'C:\OutlookAI-Q5\Install-OutlookAIAddIn.ps1' -Phase FirstRun -Execute"

**Both guests.** The Phase-7 health test declares only `Requires=AddInRegistry`, so it runs on the
unindexed guest too. **Take the checkpoint after `ADDIN-READY`**, which only the first run prints -
not after the install, which ends `INSTALLED-NEVER-RAN` by design: an installed runtime, an installed
add-in and a trust entry are a real change to the machine, and the add-in has not run yet.

## RegisterAI - the registrar that keeps the mail server registered in the AI apps (Q246)

**OutlookAI registers its mail server through RegisterAI, in every AI app RegisterAI knows and finds**,
by the maintainer's decisions of 2026-12-15 (Q246, in his words: *"do it the same as browserai"*; Q250
and Q252) and 2026-12-26 (`QUESTIONS.md` decision log). RegisterAI is his own program, from its own
repository. It makes a change with the app's own command - `claude mcp add`, `codex mcp add` - and from
1.0.0 on writes a line itself where an app has no command for it: Claude Code's rule for running the
tools without asking, in its `settings.json`, and DeepSeek Harness' entry, in its `cordis.patch.yml`
(`AGENTS.md`, the fourth exception). It reads every change back. Setup's helper
`OutlookAI.RuntimeSetup` runs it on every install, every silent update and the uninstall, the add-in at
every Outlook start, and OutlookAI Settings' AI apps tab and `outlook_health` run it too
(`McpServer/OutlookAI.Core/AddIn/McpClientRegistrar.cs`, `McpClientReconciler.cs`).

**Not below 1.0.0.** This OutlookAI names no app in its calls, and an older RegisterAI refuses a call
without one. 1.0.0 and 1.0.1 have the same options, words and exit codes, and 1.0.1 is the one to use.

| | Value |
| --- | --- |
| Product | RegisterAI, one NativeAOT executable for Windows x64, no runtime needed |
| File | `RegisterAI.exe`, version **1.0.1** (`RegisterAI.exe --version`), **3,994,624 bytes** - 1.0.0 has the same length, so the hash is what tells them apart - not Authenticode-signed |
| SHA-256 | `4DA1960787B9F906E2FCE7F7A454AFB27B49C194BED8F66DC2368EA3093DA7D6` |
| Where it comes from | `https://github.com/SixFive7/RegisterAI/releases/download/v1.0.1/RegisterAI.exe`, with `SHA256SUMS` beside it on the same release, published 2026-12-27 |
| Hash provenance | **Three-way match, 2026-12-28**: the line for `RegisterAI.exe` in the release's own `SHA256SUMS`; GitHub's asset `digest` in the release API; the SHA-256 of the file as staged. Before it, matched the same three ways: 0.4.0 on 2026-12-21 (3,100,160 bytes, `ABB2E0564E16D8103088AAF5A8E789A9FCCC48A1001B6FEEB2868D12FB731994`) and 0.3.0 on 2026-12-15 (2,765,824 bytes, `4200388652296856EDB94C81F25C92A4CF8502AC202803248B754BDB5400431D`) |
| Licence | The RegisterAI License, FSL 1.1 with an MIT future licence after five years, the maintainer's own. Its terms travel inside the executable: `RegisterAI.exe license` prints them |
| Staged at | `.work/media/RegisterAI.exe` on the host - per checkout, as every file under `.work` is |
| Pinned in | `Testbed/host/Publish-AddInPayload.ps1` (`$RegisterAiVersion`, `$RegisterAiSha256`, `$RegisterAiBytes`), which builds every release; `Tools/Publish-Release.ps1 -RegisterAiPath` passes another place through |
| Lands at | `publish\RegisterAI\RegisterAI.exe` in the build tree, so `{app}\RegisterAI\RegisterAI.exe` once installed |

**Not downloaded by any build.** BrowserAI's build takes the newest release from GitHub every time it
builds; OutlookAI's build downloads nothing beyond the media this file names, so RegisterAI is staged
once and pinned, like the VSTO runtime. A new version is a deliberate edit of the four values in
`Publish-AddInPayload.ps1`, from that release's own `SHA256SUMS`, and of this section.

**A build without the mail server needs none of it**: a plain testbed build carries neither the server
nor setup's helper, and setup then registers nothing.

## The licence clocks, and the corrections worth reading

Both clocks were measured on the guest on 2026-08-24, and the Office one again on 2026-09-15:

| | Channel | 2026-08-24 | 2026-09-15 |
| --- | --- | --- | --- |
| Windows | `TIMEBASED_EVAL` | ~82 days | not re-read; expiry lands mid-November |
| Office | KMS client, **out-of-box grace** | ~16 days | **expired** — `LicenseStatus=5`, `GracePeriodRemaining=0`, 7 days past |

**The decision was to treat the VM as disposable and rebuild when a clock expires. That does not
work for Office as configured, and the arithmetic says why.** The guest was installed on
2026-08-09; 15.7 days of Office grace remained on 2026-08-24. That is a **30-day** out-of-box
grace begun at install — not a 90-day one. **Office is the binding constraint, and it binds
roughly monthly.**

The old evaluation Windows image reset to 90 days, which is where "Windows resets to 90" came
from; the staged replacement is consumer Pro and **never expires at all** (see "Windows — staged"
above). Either way Windows never becomes the reason to rebuild — the cadence is Office's.

**DECIDED 2026-08-24: accept the monthly rebuild. RETIRED 2026-09-15 — the cadence solved a
problem that does not exist.**

The monthly rebuild was adopted because Office's 30-day grace was believed to disable the guest.
**It does not.** Measured past grace on 2026-09-15: every COM read this project uses still works,
and a cold COM start completes in 3.7 s with no dialog. Nothing stops working when that clock
runs out.

**The clock that actually bit was the corpus, and it already had a guard.** During a three-week
absence the corpus went 27 days stale and its 1-day and 7-day windows emptied — while the Office
clock, which the cadence was attached to, cost nothing. `corpus-verify` already refuses the tier
fail-closed when a declared window has emptied. So the schedule was watching the harmless clock
while the harmful one was handled.

**There are now two triggers, and neither is a calendar:**

1. **`corpus-verify` refuses.** Driven by the windows the machine actually declares in
   `windowDays`, so it fires exactly when a measurement has stopped being possible.
2. **Before a release.** Not because anything expires, but because **a from-nothing rebuild
   playbook rots exactly as quietly as a stale corpus**, and this is the moment that matters. A
   calendar is the wrong instrument for that: the guests can go untouched for months, and a
   schedule nobody needs is a schedule that gets skipped and then distrusted.

Not chosen, and still worth knowing why they were on the table: making a KMS host reachable so
`AUTOACTIVATE=1` succeeds would remove the Office clock entirely but depends on guest networking
nobody has verified; licensing the guest another way spends a licence on a machine meant to be
thrown away. **Both now buy nothing**, because the clock they would remove costs nothing.

### What past grace actually does — and it is NOT "reduced functionality"

**This file used to say that a KMS client past grace "drops Office into reduced functionality".
That is wrong, and it is wrong in the direction that changes a decision** — it made the rebuild
cadence read as a hard stop on the machine whose only purpose is driving Outlook, when the
measured behaviour is a nag.

**The term does not describe this product.** "Reduced functionality" does not appear in
Microsoft's volume-activation documentation for Office LTSC 2024 at all — not on *Overview of
volume activation of Office*, not on *Activate volume licensed versions of Office by using KMS*,
not on *Activate volume editions of Office*, all three of which state that they apply to
LTSC 2024. The phrase is two other things:

* An **Office 2007 / Windows Vista era** term, from a licensing model this product does not use.
* Separately, a live **Microsoft 365 Apps subscription** term — an unlicensed or deactivated
  subscription install, where "users can only view and print their documents. All features for
  editing or creating new documents are disabled." That is a subscription concept and cannot
  arise on a volume KMS client. Its closest documented app list is **viewer mode**, which is
  supported for "Version 1902 or later of Word, Excel, and PowerPoint" and "Version 2005 or later
  of Project and Visio". **Outlook has never been on that list.**

**The documented terminal state for a volume KMS client is "Unlicensed notification"**, and
Microsoft's own KMS licence-state table for LTSC 2024 describes it in one sentence: *"Users then
see notifications that request activation and a red title bar."* No functional loss is described.

*Activate volume editions of Office* — the page that covers 2016 through 2024 and **lists Outlook
by name** among the applications it applies to — goes further: **"there is no functionality loss
even if the licenses for KMS clients cannot be renewed."**

**State the caveat honestly, because it is a real one.** That sentence sits in a paragraph about
the **180-day renewal** path — a client that activated once and then lost its KMS host. This
guest is on the **out-of-box** path: it has never reached a KMS host at all. Both paths terminate
in `LicenseStatus 5`, which is why the sentence very likely covers this case too, but **that is
inference and not a quotation about this machine.**

**MEASURED ON THE GUEST, 2026-09-15** — 7 days past grace, `LicenseStatus=5`,
`GracePeriodRemaining=0`, `LicenseStatusReason 0xC004F056`, SKU
`Office24ProPlus2024VL_KMS_Client_AE`, channel `VOLUME_KMSCLIENT`. Outlook was running
**through** the expiry — 28 days up, `Responding=True` — and **every COM read this project uses
still works**: `CreateObject`, `GetNamespace`, `Stores`, `Accounts`, `GetDefaultFolder`,
`GetTable`, `Restrict`, `Sort`, `PropertyAccessor`. The corpus counts came back intact and
matching `Testbed/testbed.json`.

**Bound that claim to what it covers: reads.** `CreateItem`, `Save`, `Move`, `Delete` and `Send`
were **not** exercised, because mailbox-safety rule 1 forbids mutating items from ad-hoc shell
code. So "no functional loss" is measured for the read path and *inferred* for the write path
from Microsoft's wording. If a write path did degrade past grace, this measurement would not have
seen it.

**Corrected 2026-11-18: on the Exchange VM the write path DID stop past grace, and a re-arm brought
it back.** Past its grace that guest's Outlook created no item through its object model - `Items.Add`
answered E_ABORT (0x80004004) and `CreateItem` "The operation failed." - while every read worked; one
re-arm with Office's own `OSPPREARM.EXE` and an Outlook restart later, a draft was made at once and a
whole write run made every item it tried to (section below, and `Docs/live-tier-on-the-vm.md` section
4.4a). So "no functional loss" holds for the reads measured here and is wrong for creating items.

**THE COLD START WAS THE ACTUAL RISK, AND IT HAS NOW BEEN MEASURED. IT DOES NOT HAPPEN.**

The concern was a modal activation prompt appearing when Outlook is **started** on a past-grace
guest. Microsoft's server-side automation guidance says of a blocking dialog that "the
`CreateObject` function and the `CoCreateInstance` function stop responding and never finish, or
take a long time to return", and the unattended-automation article says an Office dialog "might
result in the application appearing to 'hang'". That is a hang rather than an error, which is the
expensive shape — it reads as a wedged suite rather than as a licence.

**Measured 2026-09-15 on the guest**, `LicenseStatus=5`, `GracePeriodRemaining=0`, 7 days past
grace. The guest was **restarted** so that `OUTLOOK.EXE` was genuinely not running; the probe
asserted that before touching COM and would have refused otherwise, because attaching to a
running instance is what made the earlier attempt uninformative.

```
--- precondition: Outlook must NOT be running ---
   confirmed: OUTLOOK.EXE is not running
--- COLD CreateObject, watchdogged at 150 s ---
   CreateObject returned in 3.7 s; full bind in 4.4 s - v16.0.0.17932, 1 store(s), 0 account(s)
   VERDICT: a cold COM start COMPLETED under an expired licence.
```

**No dialog appeared** — the probe enumerated titled windows in session 1 before and after and
found none either time. So the documented "no functionality loss" holds for the one path that
would actually have cost an evening.

**Two bounds on that result, both real.** It started into the **configured** `OutlookAITest`
profile. A *bare* profile — this guest's other one, which references no data file — would raise
Outlook's account-setup wizard, and that **is** a modal dialog that would hang a COM start. That
is a profile fault, not a licence fault, but the symptom is identical, so a rebuilder who sees a
cold start hang should check the profile before blaming the licence. And the **write path**
(`CreateItem`/`Save`/`Move`/`Delete`/`Send`) is still unmeasured, because mailbox-safety rule 1
puts it out of reach of a probe.

### The Exchange VM past grace: a start WITH A WINDOW meets the Activation Wizard

**Measured 2026-11-17 on `OutlookAI-Exchange`**, whose Office was installed on 2026-10-03
(`CP-02-OFFICE-INSTALLED`) and whose clock is real, never frozen - so its 30-day grace ran out around
2026-11-02, and the VM went unused until then. `LicenseStatus` 5, `GracePeriodRemaining` 0,
`LicenseStatusReason` 0xC004F056, SKU `Office24ProPlus2024VL_KMS_Client_AE`, build 16.0.17932.21000
(`Testbed/guest/Measure-SignatureRoaming.ps1 -Step R0`).

- **Every start of Outlook with a window** - `OUTLOOK.EXE /profile Outlook`, as
  `Testbed/guest/Start-OutlookUnelevated.ps1` starts it - raised a modal **"Microsoft Office Activation
  Wizard"** (class `NUIDialog`: "This copy of Microsoft Office is not activated", Change Product Key,
  Close) **before** the Explorer window, and the Explorer did not open until the wizard was closed: one
  start sat 277 s until it was clicked away by hand. Its title bar then reads "(Product Activation
  Failed)". Measured four times that day, every time.
- **A COM start did not** (`OUTLOOK.EXE -Embedding`): the add-in's first run started Outlook over COM
  and its check for a window left on screen passed - the 2026-09-15 result above, on this guest too.
- **What the testbed does about it, since 2026-11-17:** `Start-OutlookUnelevated.ps1` closes the
  wizard with its own Close button (WM_CLOSE to that window if the button cannot be pressed), never
  anything else on it, prints an `ACTIVATION-WIZARD-DISMISSED` line for each and
  `ACTIVATION-WIZARD-DISMISSALS <n>`, and fails the start if the wizard stays up;
  `Testbed/host/Invoke-LiveTierOnGuest.ps1` records the count in `summary.txt` ("outlook    started
  by this run ... Office's activation wizard dismissed 1 time(s)") and `summary.json`
  (`outlookStart`). Measured: dismissed 4 to 8 s after the start, Explorer up 3 s later.
- **Also seen past grace, cause not established:** File > Options is disabled -
  `GetEnabledMso('ApplicationOptionsDialog')` reads False and the File tab shows Options greyed. Account
  Settings and the Signatures dialog still open.
- The two Outlook guests do not meet the wizard: their clocks are frozen at 2026-10-03, 18 days after
  their Office was installed, inside the grace.
- **Past grace Outlook creates no item, and a re-arm fixes it (decision 206 (a), measured 2026-11-18).**
  Read before: `LicenseStatus` 5, `LicenseStatusReason` 0xC004F056, `GracePeriodRemaining` 0,
  `RemainingAppReArmCount` and `RemainingSkuReArmCount` 3. Over PowerShell Direct, elevated,
  `C:\Program Files\Microsoft Office\Office16\OSPPREARM.EXE` with no argument: exit 0, "Microsoft Office
  rearm successful." Read after: `LicenseStatus` 2 (out-of-box grace), `LicenseStatusReason` 0x4004F00C,
  `GracePeriodRemaining` 43,200 minutes - 30 days, to about 02:56 on 2026-12-18 - and both re-arm counts
  2. Outlook restarted gracefully (`Testbed/host/Restart-Guest.ps1 -Execute`), started again without the
  Activation Wizard, and made a draft at the first try. The re-arm is in checkpoint
  `CP-09-OFFICE-REARMED`; a checkpoint restored from before it brings the expired grace back.

### Reading the licence state — the query, and why it is shaped this way

Measured 2026-09-15. Written down rather than left to be re-derived, because it is non-obvious in
three separate places:

    SELECT Name, Description, LicenseStatus, LicenseStatusReason, GracePeriodRemaining, PartialProductKey
    FROM   SoftwareLicensingProduct
    WHERE  ApplicationID = '0ff1ce15-a989-479d-af46-f275c6370663'
      AND  PartialProductKey IS NOT NULL

* **It works unelevated** — verified on a token where `IsInRole(Administrator)` is `False`. A
  preflight that needed elevation would not be a preflight.
* **Filter in the query, not afterwards.** **241 ms** filtered, against **10,679 ms** enumerating
  the class and filtering in PowerShell — a 44× difference. The naive form is unusable in a
  preflight; the filtered form is cheap enough that there is no argument against running it.
* **`PartialProductKey IS NOT NULL` is load-bearing.** Without it, a perfectly healthy machine
  returns keyless SKU-catalogue rows carrying `LicenseStatus = 0`, so a check phrased as "any row
  that is not Licensed" fires on **every** healthy machine, forever.
* `0ff1ce15-a989-479d-af46-f275c6370663` is Office's `ApplicationID`. It is the same on every
  machine and every Office version.

`LicenseStatus` values, and what a preflight should do with each:

| | Meaning | Preflight |
| --- | --- | --- |
| 0 | Unlicensed | refuse |
| 1 | Licensed | proceed |
| **2** | **Out-of-box grace** | **warn** — `GracePeriodRemaining` is the countdown, in **minutes** |
| 3 | Out-of-tolerance grace | warn |
| 4 | Non-genuine grace | warn |
| **5** | **Notification** | **refuse** — grace is at zero |
| 6 | Extended grace | warn |

**Branch on the status before reading the number.** On a *licensed* KMS client
`GracePeriodRemaining` is the 180-day renewal countdown, not an expiry — read naively it reports
a healthy machine as one about to die.

**A trap worth recording: the query can return zero rows transiently while `sppsvc` is starting.**
"The query failed" and "no Office is installed" must not collapse into one answer, or the check
fails **open** on exactly the fault it exists to catch.

### The preflight check was NOT built, and the query above is kept anyway

**Built for the Exchange VM after all, on 2026-12-15 (decision 220 (a)).** The measurement this
section asked for came on 2026-11-17: past the grace Outlook there creates no item through its
object model, so every write test fails at its first item (above, and runbook §4.4a). Since then
`Testbed/host/Invoke-LiveTierOnGuest.ps1` runs the query above on the Exchange VM before every run,
retried for a minute while it returns no row; puts the grace left, the day it ends and the re-arms left
in the summary; and past the grace keeps the run to the tests that write nothing instead of failing
every write test. It branches on the status before the number, and no row reads as NOT READ, which
leaves the run's filter as it is - the two rules below. The Outlook guests have no such check: the
effect was measured on the Exchange VM alone. What follows is the record of 2026-09-15.

**DECIDED 2026-09-15: not building it.** Both justifications it was ever given were measured
false. It was first written on "past grace, Office drops into reduced functionality" — a term
that does not apply to this product at all. It was rewritten on "the startup-hang risk is
unquantified" — and the cold start was then measured at 3.7 s with no dialog. What survived was
only "241 ms is cheap", which is an argument for adding a check to anything, and was not the
argument that was authorised. The standing instruction is **"if it does not impact our work, do
nothing"**, and it does not.

**The argument that once carried it, and why it no longer applies.** It used to read: *a cadence
that depends on remembering gets skipped exactly once, and then the tier stops with no visible
cause* — and a three-week absence duly skipped it, leaving the guest 7 days past grace. That
reasoning was sound while the licence was believed to stop the tier. It doesn't. **The tier did
not stop; nothing stopped.** The clock worth watching was the corpus, and `corpus-verify` was
already watching it fail-closed.

**Why the query above is kept in this file even so.** It is a measured, non-obvious recipe — the
unelevated access, the 44x cost difference, the load-bearing `PartialProductKey` clause, the
branch-before-the-number rule and the `sppsvc` fail-open trap are all things somebody would
otherwise have to rediscover. Keeping the knowledge is free; building the check was not
justified. **If a future measurement shows the write path or an escalated licence state does
break something, this is the recipe to build the gate from** — the reason to close was the
absence of impact, not the absence of a mechanism.

**The consequence reaches further than the check.** The monthly rebuild cadence was adopted
because Office's 30-day grace was believed to disable the guest. It does not. Nothing measured so
far stops working when that clock runs out, so **the thing that actually forces a rebuild is
corpus staleness, not the licence** — and that already has a fail-closed guard in
`corpus-verify`, which refuses the tier when a measurement window has emptied. Left open in
`TODO.md` pending the maintainer's decision, because closing a mailbox-adjacent safety item and
retiring a rebuild cadence are both theirs to make, not an agent's.

## The Office version gap between host and guest — an ACCEPTED KNOWN LIMIT

**Measured 2026-09-15.**

| | Host (the maintainer's machine) | Guest (the testbed) |
| --- | --- | --- |
| `ProductReleaseIds` | `ProPlusSPLA2021Volume` (plus Project and Visio) | `ProPlus2024Volume` |
| Build | 16.0.**14334**.20848 | 16.0.**17932**.20884 |
| Audience / channel | `Production::LTSC2021` | `PerpetualVL2024` |
| Licensing | **MAK, `LicenseStatus=1`, no grace clock at all** | KMS client, `LicenseStatus=5` |

**DECIDED 2026-09-15: stay on Office 2024.** Recorded here as a **known limit**, not as a
non-issue, because three things have to survive the decision.

**1. It is a deliberate exception to this testbed's own governing principle.** "The host
configuration the guests match" above says the guests copy the maintainer's machine on purpose,
because that is where the userbase sits — and that argument is what justified carrying the locale
over verbatim rather than tidying it to en-US. The Office *version* does not follow it. There are
**3,598 builds** between the machine the live tier is validated on and the machine the maintainer
runs. Saying so plainly is better than leaving a reader to find the inconsistency and assume it
was an accident.

**2. Practical consequence: an Outlook build difference is the FIRST thing to suspect** when a
live test behaves differently on the VM than on the maintainer's machine. `Docs/live-tier-on-the-vm.md`
section 2.1 already says as much; this table is the measured reason it says it, and section 9
records the limit.

**3. The grace clock is an artefact of the guest being a KMS client — the userbase never sees
it.** The maintainer's own Office is MAK-activated: `LicenseStatus=1`, no clock of any kind, no
renewal countdown, nothing to expire. So the 30-day rebuild cadence above is a property of **the
testbed's licensing choice**, not of Office 2024 and not of anything a user experiences. That
matters because the cadence has previously been discussed as though it described reality.

**4. The policy is settled: perpetual releases only, never a subscription (decided 2026-09-24).**
The guests stay on LTSC 2024. The maintainer's workstation stays on LTSC 2021 until he chooses to
move it, and meanwhile counts as a production user on an older version. There is therefore **no
current-channel coverage anywhere**, and that is accepted — see `Docs/live-tier-on-the-vm.md`
section 9 for the full reasoning.

**LTSC 2024 is not the last perpetual release.** In its April 2024 *preview* announcement of
LTSC 2024, Microsoft said it is committed to another on-premises release after it; an independent
analyst reads the usual three-year cadence as pointing to around 2027. When that ships, moving the
guests is a change of staged media here, not a rebuild by hand. **Evidence class, stated
honestly:** the commitment is recorded here as REPORTED - Microsoft's page renders client-side and
could not be read verbatim when this was written (2026-09-24), so the sentence was not quoted from
it directly. Sources:
[Upcoming preview of Microsoft Office LTSC 2024 (Microsoft Tech Community)](https://techcommunity.microsoft.com/blog/microsoft_365blog/upcoming-preview-of-microsoft-office-ltsc-2024/4082963),
[Microsoft's subscription-free 'perpetual' Office LTSC 2024 (Directions on Microsoft)](https://www.directionsonmicrosoft.com/microsofts-subscription-free-perpetual-office-ltsc-2024-to-ship-this-year/),
[Office 2024 and Office LTSC 2024 FAQ (Microsoft Support)](https://support.microsoft.com/en-us/office/lifecycle/office-2024-and-office-ltsc-2024-faq).

## The build VM - two of the media above, and nothing new

**`OutlookAI-Build`, the third machine (`Testbed/README.md` section 1c; Q94 and Q102, 2026-10-03),
needs no media this file does not already name.** It is built from the Windows image above, with
the same answer file and so the same locale, time zone and keyboard as the guests, and from the
.NET SDK above, pinned by the same SHA-512 - both staged once and reused. It has **no Office**
(none of the non-live tests needs it - decision D3 of `Docs/overnight-review-2026-10-03.md`), so
it needs neither the Office Deployment Tool nor the VSTO runtime, and no mail sink, because no
test there sends mail. Its NuGet feed and its source are artefacts, staged from a commit by
`Testbed/host/Publish-LiveTierPayload.ps1` (above).

| Media | On the build VM |
| --- | --- |
| Windows 11 image | yes - the unattended install, 2026-10-03 |
| .NET SDK 11.0.100 and 10.0.404 | yes, since `CP-04-SDK11-TEST-READY-UTC` (2026-11-18, Q172) - `C:\OutlookAI-Q5\media\`, installed by `Testbed/guest/Install-DotnetSdk.ps1`; 10.0.401 in `CP-01` to `CP-03` |
| Office Deployment Tool and `Testbed.xml` | no - an optional later step (README section 1c), for the day a test needs Office |
| Mail sink, VSTO runtime | no |

**Budget, measured on the host 2026-10-03, about 39 GB in all:** the base VHDX 21.3 GB (Windows,
at `CP-01-WIN-CLEAN`); the differencing disk from there to the base checkpoint 14.8 GB (the SDK,
the feed, the package cache, a built suite and Windows's own first hour); the base checkpoint's
saved memory 1.6 GB, and the VM's saved state between runs another 1.6 GB - saved memory is
written sparse, so 6 GB of RAM costs 1.6 GB of disk. A run writes into a differencing disk of
its own, which the restore at its end discards: straight after one, it held 30 MB.

## The Exchange VM - the same media, and the one VM that is online

**`OutlookAI-Exchange` (`Testbed/README.md` section 1d; Q108 to Q111, 2026-10-03) needs no media
this file does not already name.** Windows from the image above, unattended, with the same answer
file; Office from `.work/office-odt/Testbed.xml`, unchanged; the .NET SDK pinned above - 10.0.401
until 2026-11-18, 11.0.100 and 10.0.404 since (Q172). Two things come out differently, both because it
is online (Q111):

* **Office came from Microsoft's content network, so it is a later build of the same channel**:
  16.0.17932.21000, against the other guests' 16.0.17932.20884 (`PerpetualVL2024`, x64, and updates
  off from then on, as `Testbed.xml` says). The install took 2.3 minutes.
* **Its licence is a KMS client in out-of-box grace, exactly as offline**: `VOLUME_KMSCLIENT`, read
  after Outlook's first start. No KMS host answers it, so `AUTOACTIVATE=1` activated nothing and
  consumed nothing - the key `Testbed.xml` carries behaves as a KMS client key there too.

No mail sink (Q108), and no VSTO runtime: the add-in is not on this VM (`TODO.md`).
## The rule

**Never destroy a working testbed before the replacement runs.**

Build the new machine alongside the old one, prove it, and only then remove the old. The overlap
costs disk; the alternative cost, on a machine with no staged media, is the testbed itself. This
is not hypothetical caution — it is what the survey on 2026-08-24 prevented.

**Followed to the end for the original guest.** `OutlookAI-TestVM` was deleted on 2026-10-03
(Q105 (a)) - only once both script-built guests and the build VM were in service in its place, and
after a check that no disk chain of the VMs that remain referred to any file of it, repeated
after the deletion.
