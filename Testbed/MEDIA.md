# The install files

What the test machines and a release are built from and this repository does not hold: which file, from where, which
version, how it is checked, and what to do when it is no longer offered. Most of them are Microsoft's, which a public
repository may not hand out, and all are too large for one. One command fetches and checks nearly all of it:

    pwsh -File Testbed/host/Get-TestbedMedia.ps1             # what is there and right, and what is missing
    pwsh -File Testbed/host/Get-TestbedMedia.ps1 -Execute    # fetches what is missing, 6.6 GB for everything

It puts everything in `.work\media\` of the checkout, which git ignores and where every script looks. The Windows image
is the one file to get by hand (below). `Testbed/media/media.json` is the list the scripts read; the tables below say the
same, and the script's `-SelfTest` holds the two together. A file under another hash is refused, never used.

**`.work\` is no store.** It may be cleared: on the maintainer's PC a folder in it goes when nothing has touched it for 31
days. Run the first command before a rebuild starts, not halfway through it.

**Which machine takes what:**

| | Windows | .NET SDK | Office LTSC 2024 | Mail sink | VSTO runtime | RegisterAI |
| --- | --- | --- | --- | --- | --- | --- |
| Build VM | yes | yes | - | - | - | - |
| The two Outlook guests | yes | yes | yes | yes | yes | - |
| Exchange VM | yes | yes | yes | - | yes | - |
| A release | - | - | - | - | yes | yes |

Office LTSC 2021 is for the measurements on the older version alone (runbook sections 4.15, 4.20 and 4.22). A machine that
tests the installed product with its mail server needs RegisterAI too (`Publish-AddInPayload.ps1 -WithServer`).

## Windows

| | |
| --- | --- |
| File | `Win11_25H2_EnglishInternational_x64_v2.iso`, 8,486,862,848 bytes |
| SHA-256 | `66b7b4b71763ed6f9b2ce29326ed9284544da6f5283d00329921540c01aaaeea` |
| Compared with | Microsoft's own list of hashes for the 25H2 images, line "English International 64-bit". Microsoft's page shows the hashes of the images it offers now; the list with this one was read from a page that copied it |
| From | `https://www.microsoft.com/en-us/software-download/windows11`, "Download Windows 11 Disk Image (ISO) for x64 devices": multi-edition, then the language **English International**. Take the American page: the British one does not list that language. The page gives an address that lasts a day, so no script can fetch it |

**Why this one.** It is the consumer image and carries Pro, the edition of the maintainer's PC. Unactivated it puts up a
watermark and never expires, where an evaluation edition ends after 90 days. And English **International** gives the
display language of the PC the guests are made after: that PC prefers English (Netherlands), for which Windows has no
translation, so it shows en-GB.

**When the page offers a newer image**, as it does since the 2026 update: use the 25H2 image when a copy with the hash above
is at hand, and otherwise the one the page gives. Compare that one with the hash the page shows under "Verify your
download", put its name, length and hash in `media.json` and in the table above, and write its name for the old one in the
lines of `Testbed/README.md` that call `New-TestbedVm.ps1`.

**The page gives Windows 11 26H2, and it works**: `Windows11_Client_x64_en-gb_26300_9457.iso`, 9,061,271,552 bytes, SHA-256
`7e3f373bd3c2321b5d5125dfcf718dfbf1a0abc50a267118669951890df98a5d` on the page. A build VM was made from it with the same
scripts and the same answer file, nothing changed, up to the base every run restores. What differs is the build number,
10.0.26300; the languages, formats, keyboard, time zone and power settings came out the same. The source builds on it
without a network, and the whole non-live suite and every self-test pass there. **Not tried on it: Office and the live
tests.** Windows Search is a part of Windows, so for an Outlook guest measure again what the runbook says of the index
(section 2.4), and take the machine as right once a whole run of its tests is green.

## The host configuration the guests match

**The guests are made after the maintainer's own PC on purpose**, not after a tidy en-US default: most people who use
OutlookAI have a machine like that one, and a tidy one would not show the faults they meet. What was read on it:

| Setting | Value | Read with |
| --- | --- | --- |
| OS | Windows 11 Pro, 10.0.26200 (25H2) | `Win32_OperatingSystem` |
| Base install language | en-US (`OSLanguage` 1033, `Locale` 0409) | `Win32_OperatingSystem` |
| MUI languages present | en-US, en-GB, nl-NL | `Win32_OperatingSystem.MUILanguages` |
| **Effective display language** | **en-GB** | `Get-UICulture` |
| **Preferred language list** | **en-NL** (English, Netherlands), then **nl-NL** | `Get-WinUserLanguageList` |
| **System locale** (non-Unicode / ANSI) | **en-US** | `Get-WinSystemLocale` |
| **User locale / formats** | **nl-NL** | `Get-Culture` |
| Date format | `d-M-yyyy`: 25 August 2026 reads `25-8-2026` | `Get-Culture` |
| Number format | decimal `,`, group `.`: 4000.5 reads `4.000,50` | `Get-Culture` |
| Currency / first day of week | euro / Monday | `Get-Culture` |
| Home location | Netherlands, **GeoId 176** | `Get-WinHomeLocation` |
| **Keyboard, both languages** | KLID **`00020409`**, United States-International | input tips `2000:00020409` and `0413:00020409` |
| Time zone | **`W. Europe Standard Time`**, daylight saving on | `Get-TimeZone` |

Windows gives en-NL a number at run time (`0x2000` on that PC), so an answer file cannot hold it:
`Testbed/guest/Complete-FirstLogon.ps1` sets the languages at the first logon. The guests show `4.000,50`, which is the
point: a test that passes on an en-US machine alone hides a fault the maintainer has. The build VM differs in one thing,
its time zone, which is UTC (`Testbed/README.md` section 1c).

## Office

| | Office LTSC 2024 | Office LTSC 2021 |
| --- | --- | --- |
| Version | **16.0.17932.20884** | **16.0.14334.21116** |
| Configuration | `Testbed/media/office-ltsc2024.xml`: `ProPlus2024Volume`, channel `PerpetualVL2024`, 64-bit, en-us and nl-nl | `Testbed/media/office-ltsc2021.xml`: `ProPlus2021Volume`, channel `PerpetualVL2021`, 64-bit, en-us |
| Install files | 18 files, 4.0 GB, each with its length and SHA-256 in `media.json` | 13 files, 2.3 GB, the same |
| Disc image made of them | `office-ltsc2024-16.0.17932.20884.iso` | `office-ltsc2021-16.0.14334.21116.iso` |

Both come through Microsoft's **Office Deployment Tool**, `officedeploymenttool_17830-20162.exe`, 3,733,080 bytes, SHA-256
`a8a4de8802352348c1218298cbad68c6bc4ec5fd247e9b70eba01098e121637c`, from
`https://download.microsoft.com/download/2/7/A/27AF1BE6-DD20-4CB4-B154-EBAB8A7D4A7E/officedeploymenttool_17830-20162.exe`.
`Get-TestbedMedia.ps1` takes `setup.exe` out of it, has that download the version the configuration names, checks every
file, and makes one disc image of the files, `setup.exe` and the configurations. Fetched from Microsoft a second time, every
file was the same. An image that is there is used as it is: after a change to a configuration, delete the image first.

**No configuration holds a product key, and none is needed.** At the first start of one of its programs, volume Office puts
in Microsoft's public KMS client key by itself, which activates nothing without a KMS server; "The licence clocks" below says
what that means. Installed so on a clean Windows, both versions came out as the guests have them.

**What each choice in them is for:**

* **`ExcludeApp OutlookForWindows`** keeps Office from putting the new Outlook in. OutlookAI works through classic Outlook's
  COM object model, and the new one has none. Windows 11 brings a stub of it, version 1.0.0.0, which stays and does no harm.
* **`Updates Enabled="FALSE"` and a fixed `Version`**: an Office that updates itself makes a checkpoint mean something else
  without a word.
* **`Display Level="None"`** and `AcceptEULA`: nobody is there to answer a window.
* **`ProPlus` alone**, without Visio and Project: Outlook is what is tested, and Word draws its messages.

### Installing Office on a guest

A guest has no network, and `setup.exe /configure` downloads what it does not find, so the files come in on the disc image.
Over the clean Windows of `CP-01-WIN-CLEAN`, about four minutes:

    $vm = '<the machine>'
    Set-VMDvdDrive -VMDvdDrive @(Get-VMDvdDrive -VMName $vm)[0] -Path (Resolve-Path .work\media\office-ltsc2024-16.0.17932.20884.iso).Path

then on the guest, over PowerShell Direct:

    D:\setup.exe /configure D:\office-ltsc2024.xml | Out-Null; $LASTEXITCODE

For LTSC 2021 over an Office that is there, run `D:\setup.exe /configure D:\office-remove.xml` first, then the same line with
`office-ltsc2021.xml`, from its own image.

**Empty the drive before the checkpoint.** A checkpoint taken with the disc in it needs the image for as long as it exists,
and Hyper-V takes some seconds to let go:

    Get-VMDvdDrive -VMName $vm | ForEach-Object { Set-VMDvdDrive -VMDvdDrive $_ -Path $null }
    while (@(Get-VMDvdDrive -VMName $vm).Path -match '.') { Start-Sleep 1 }

### When Microsoft no longer has a version

The day Microsoft's content network no longer has a version, `setup.exe /download` ends with an error.
Then take the newest of the same channel - Microsoft lists them under "Update history for Office LTSC 2024" and "Office LTSC
2021", `https://learn.microsoft.com/officeupdates/update-history-office-2024` and `.../update-history-office-2021`:

1. Put its number in the configuration's `Version` and in `media.json`'s `version` and `image`, and run the script. It
   ends with the files it does not know and leaves them in `.work\media\office-ltsc2024\`.
2. See that Microsoft signed them (`Get-AuthenticodeSignature` on every `.cab`), and record them in `media.json`:

       Set-Location .work\media\office-ltsc2024
       Get-ChildItem Office -Recurse -File | ForEach-Object { [ordered]@{ path = (Resolve-Path -Relative $_.FullName).Substring(2).Replace('\', '/'); bytes = $_.Length; sha256 = (Get-FileHash $_.FullName).Hash.ToLowerInvariant() } } | ConvertTo-Json

3. Run the script again, install, and run the whole live tier on both kinds of guest. What the runbook says of Outlook's
   own behaviour - its crashes, its windows, its drafts - was measured on the version it names.

## The .NET SDK

| | |
| --- | --- |
| File | `dotnet-sdk-11.0.100-win-x64.exe`, 236,244,816 bytes |
| SHA-512 | `9777f9c9b8ea136a3aa5284f6bd33b0f1b3133fbc96d05d5c725683ccc101bc2fb2830c4182e199ec236c61a5e703a77b05770dcf3c881552ef77c7ada0584ff` |
| Compared with | Microsoft's `https://builds.dotnet.microsoft.com/dotnet/release-metadata/11.0/releases.json`, release 11.0.0, the entry `dotnet-sdk-win-x64.exe` (it names the file without the version) |
| From | `https://builds.dotnet.microsoft.com/dotnet/Sdk/11.0.100/dotnet-sdk-11.0.100-win-x64.exe` |
| Installed by | `Testbed/guest/Install-DotnetSdk.ps1 -ExpectedSha512 <the hash above> -Execute`, which wants the hash named: one that travels with the file it checks proves nothing |

The live tier is an xUnit suite, and what keeps a mailbox safe during a run - the count of every store before and after, the
list of stores that may be written, the sweep at the end - lives in its fixtures. So a guest runs `dotnet test`, and needs an
SDK. It has to be the x64 one: the index tier reads the `Search.CollatorDSO` provider, which has no 32-bit side here. No
`global.json` pins the version, so a machine builds with the newest SDK it has.

**An SDK alone does not run the suite.** The guest has no network, so it also gets the source and every NuGet package.
`Testbed/host/Publish-LiveTierPayload.ps1` makes both from a commit, `Source.zip` and `NuGet.zip`; `Testbed/README.md` says
where they go. And the live tier needs the machine's own settings file, which `Testbed/host/New-LiveTestSettings.ps1` makes
from `Testbed/testbed.json`; without it the tier refuses to start.

**Only an older revision of this repository, one that targets .NET 10, needs more**, and no machine gets it unless such a
revision has to be tested. SDK 11 builds it with .NET 10's packs, which SDK 10.0.404 brings:
`dotnet-sdk-10.0.404-win-x64.exe`, SHA-512
`c86b0aeb8c5ce0cd6dd290fb2b10bb112302d849d05cbcbcbc0ed4e5a15f66d1376e05bc77910bf66580d6a779390ec863e2bd6e51e7e21880d587b8b30c7b08`,
from Microsoft's .NET 10 download page, installed first (`Install-DotnetSdk.ps1 -InstallerPath <it>
-ExpectedSdkVersionPrefix 10.0.404 -ExpectedSha512 <hash> -Execute`).

## The mail sink

| | |
| --- | --- |
| File | **Inbucket 3.1.1**, `inbucket_3.1.1_windows_amd64.zip`, 11,444,052 bytes |
| SHA-256 | `232fb49c92f88505be1feceb4be90b70ca59bb7853216dee7c8b2814c85235d0` |
| Compared with | the maintainers' own `inbucket_3.1.1_checksums.txt` on the release, and GitHub's digest of the file |
| From | `https://github.com/inbucket/inbucket/releases/download/v3.1.1/inbucket_3.1.1_windows_amd64.zip` |
| Installed by | `Testbed/guest/Install-MailSink.ps1 -ExpectedSha256 <the hash above> -Execute`, on the two Outlook guests |

Many live tests send mail and need it to come back (runbook section 1.4), and the guests have no network, so a server on
`127.0.0.1` takes what Outlook sends and hands it back over POP3. It is the one third-party program on the guests, an
exception the maintainer made for this job alone (`AGENTS.md`, "Dependencies"): MIT licence, no key, no account, no
telemetry found in its source, one program without a runtime.

**Why Inbucket and not Mailpit or smtp4dev** (all three read at the source; runbook section 2.7 compares them): its POP3 takes
any password and also none, where an Outlook that asks for one hangs a guest; and it files mail by recipient, where the other
two show every message to every account.

A newer release: put it in `media.json`, the table above, step 5b of `Testbed/README.md` section 1, and as `-PackagePath` in
`Testbed/guest/Install-MailSink.ps1`, whose default has the version in its name. Then run the install and its `-Verify` again.

## The add-in and a release

`Testbed/host/Publish-AddInPayload.ps1` builds the add-in from a commit with the product's own installer, for a guest and for
a release alike. It needs two files, and holds both to this list:

| | VSTO runtime | RegisterAI |
| --- | --- | --- |
| File | `vstor_redist.exe` 10.0.60917.00, 41,828,424 bytes | RegisterAI **1.0.1**, `RegisterAI.exe`, 3,994,624 bytes |
| SHA-256 | `cfe1a40bbe4a50022db2164abdb0154984e2cecb761a23cdc81cb5754f6e0a18` | `4da1960787b9f906e2fce7f7a454afb27b49c194bed8f66dc2368ea3093da7d6` |
| Compared with | Microsoft's signature on the file, and the hash of Microsoft's own download | the `SHA256SUMS` of its release, and GitHub's digest of the file |
| From | `https://download.microsoft.com/download/5/d/2/5d24f8f8-efbb-4b63-aa33-3785e3104713/vstor_redist.exe`, never the `aka.ms` short address, which once gave a web page | `https://github.com/SixFive7/RegisterAI/releases/download/v1.0.1/RegisterAI.exe` |
| What for | Office's runtime for add-ins like this one. The installer carries it. A guest also gets the file itself, because the installer leaves it out when it runs silently | the maintainer's own program that registers the mail server in the AI apps on a PC (`AGENTS.md`, "Dependencies"). Only a build that carries the mail server needs it: every release, and `-WithServer` |

RegisterAI not below 1.0.0: OutlookAI names no app in its calls, and an older one refuses that. A new version of either is an
edit of `media.json` and of this table. For RegisterAI also of `THIRD-PARTY-NOTICES.txt`, which names its version: the build
refuses another one. For the VSTO runtime also of `Testbed/guest/Install-OutlookAIAddIn.ps1`, which goes into the guest alone
and so holds the hash itself.

**A release rehearsal** (`Testbed/host/Invoke-ReleaseRehearsal.ps1`) fetches the newest release and Microsoft's .NET packages
itself into `.work\media`, and refuses one without the hash its maker publishes. Two programs it does not fetch: a copy of
`claude.exe` and one of `codex.exe`, in `.work\media\ai-apps`. Any version does, and no login goes with them. Claude Code's
own installer, `https://claude.ai/install.ps1`, puts its program at `%USERPROFILE%\.local\bin\claude.exe` (last used:
2.1.358); Codex' is `codex-x86_64-pc-windows-msvc.exe` of `https://github.com/openai/codex/releases`, renamed (last used:
0.180.0-alpha.5.1). Without that folder the rehearsal leaves both apps out, and says so.

## The programs on the PC that builds

Nothing here fetches or installs them. What the scripts call, with the version they were last run with:

| Program | Version | From | For |
| --- | --- | --- | --- |
| Windows with Hyper-V | Windows 11 Pro | Windows' own optional feature | every test machine |
| PowerShell 7 and Git for Windows | 7.7.1, 2.56.1 | `https://github.com/PowerShell/PowerShell/releases`, `https://git-scm.com/downloads/win` | every script |
| .NET SDK | 11.0.101 | `https://dotnet.microsoft.com/download/dotnet/11.0` | the suite's packages, the mail server, a release |
| Visual Studio with the workload **Office/SharePoint development** | 2026 Community 18.13 | `https://visualstudio.microsoft.com/downloads/` | the add-in: nothing else carries the build steps of an Office add-in |
| Inno Setup 6 | 6.7.3 | `https://jrsoftware.org/isdl.php` | the installer |
| Windows SDK (`signtool.exe`) and GitHub's `gh` | 10.0.26100, 2.108.0 | `https://developer.microsoft.com/windows/downloads/windows-sdk/`, `https://cli.github.com` | a release only |
| Windows ADK, Deployment Tools (`oscdimg.exe`) | 10.1.26100 | `https://learn.microsoft.com/windows-hardware/get-started/adk-install` | not needed: the disc images are made with it where it is there, and with what Windows has where it is not |

The build VM needs the first three alone. A testbed build of the add-in signs with a key of its own that it makes and deletes;
only a release needs the maintainer's certificate.

## The licence clocks

**Windows has none**: unactivated it never expires.

**Office has one, of 30 days, from the first start of one of its programs.** It is a KMS client that finds no KMS server.
Before that first start the query below gives no row at all; a minute after it, 43,199 minutes and three re-arms were left.
Past the 30 days:

| | |
| --- | --- |
| Outlook starts over COM | yes, without a window |
| Outlook starts with a window | only once the "Microsoft Office Activation Wizard" is closed; `Testbed/guest/Start-OutlookUnelevated.ps1` closes it and says so |
| It reads | yes, everything this project reads |
| **It creates an item** | **no**: `Items.Add` answers E_ABORT, `CreateItem` "The operation failed." |
| File > Options | greyed out |

So such a machine runs the tests that only read. Microsoft's documentation of the state names notifications and a red title
bar, and not this.

**What each machine does about it:**

* **The two Outlook guests** never get there: their clocks stand still inside the 30 days (runbook section 4.5).
* **The Exchange VM's** clock is real. `C:\Program Files\Microsoft Office\Office16\OSPPREARM.EXE` starts the 30 days again, as
  often as the licence query below says is left. On the Exchange VM the way on after the last re-arm is a new build from
  its own list, which starts 30 days and the re-arms afresh: runbook section 4.4a, "When Office's licence runs out".
* **The build VM** has no Office.

**An Office installed on a clean Windows has its 30 days and its three re-arms whole**, so a machine whose licence has run
out is built anew, and that is all it costs.

An Outlook whose profile holds no data file raises its account wizard, which hangs a COM start as a licence window would. Look
at the profile before the licence.

### Reading the licence state

    SELECT Name, Description, LicenseStatus, LicenseStatusReason, GracePeriodRemaining, RemainingAppReArmCount, PartialProductKey
    FROM   SoftwareLicensingProduct
    WHERE  ApplicationID = '0ff1ce15-a989-479d-af46-f275c6370663'
      AND  PartialProductKey IS NOT NULL

| `LicenseStatus` | Meaning | |
| --- | --- | --- |
| 0 | Unlicensed | no licence at all |
| 1 | Licensed | |
| **2** | **Out-of-box grace** | `GracePeriodRemaining` is what is left, in **minutes** |
| 3, 4, 6 | Other kinds of grace | the same |
| **5** | **Notification** | the 30 days are over |

* **Filter in the query**: 241 ms, against 10.7 s for reading the class and filtering after. It needs no administrator.
* **Without `PartialProductKey IS NOT NULL`** every healthy machine shows rows with `LicenseStatus` 0, of products nobody
  installed.
* **Look at the status before the number**: on an activated machine the number is a renewal countdown, not an end.
* **No row** means that no Office program has started yet, or that the licence service is still starting. Ask again for a
  minute, and never read it as "no Office".
  `Testbed/host/Invoke-LiveTierOnGuest.ps1` does so before every run on the Exchange VM, and past the 30 days keeps the run to
  the tests that write nothing.

## The Office version gap between host and guest

The guests and the Exchange VM run Office LTSC 2024, the maintainer's PC runs LTSC 2021 (16.0.14334), activated for good: the
one place where the guests do not follow the PC. One checkpoint of the unindexed clone has LTSC 2021 too (runbook section
4.7a). When Outlook behaves otherwise on a guest than on a PC with the older version, suspect the
version first. Perpetual versions only, never a subscription, and no later Office is expected (`AGENTS.md`). Runbook section
9 has the limit, and the image of LTSC 2021 above is there to measure it.

## The rule

**Never destroy a working testbed before its replacement runs.** Build the new machine beside the old one, prove it, and only
then remove the old. The overlap costs disk; without it, an install file that is no longer offered costs the testbed.
