using System.Diagnostics;
using System.Globalization;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Text.RegularExpressions;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// What the product's drafts look like when they leave Outlook, many times over and in the states a person has: with
/// Outlook's window open and without one, sent by the product and from Outlook's own window after something was typed
/// there, revised by update_draft, and with a file attached. The regular check is one of each
/// (<see cref="LiveDraftsLeaveAsNormalMailTests"/>); this gives the numbers behind it, and holds the reader and the
/// product's own look at a saved draft to two controls that must go wrong.
/// <para>
/// Its first run, on 2026-12-28 at commit 98f8b854, found that Outlook's "Message" page, which OutlookAI then added to a
/// draft so that an edit was kept without a window, makes the mail leave as plain text with a winmail.dat - 72 of 72, and
/// nothing set on the draft afterwards undid it.
/// </para>
/// The rows, the raw mails and saved copies of some drafts go to the test's output. Nothing is sent to anyone but the hub
/// itself (Q110), and every item carries the tag and the run's marker.
/// </summary>
[Collection(LiveCollections.ComposeSurface)]
[Trait("Category", "Live")]
public sealed partial class LiveDraftOnTheWireTests
{
    private const string Common = "http://schemas.microsoft.com/mapi/id/{00062008-0000-0000-C000-000000000046}/";
    private const string Tag = "http://schemas.microsoft.com/mapi/proptag/0x";
    private const string TypedByHand = "Nog iets getypt. ";
    private const string AttachedName = "bijlage.txt";

    /// <summary>Outlook's number for the folder with the sent mails.</summary>
    private const int SentItems = 5;

    /// <summary>PidLidCustomFlag, which a draft with a page of its own carries.</summary>
    private const string CustomForm = "0x85420003";

    /// <summary>How the product comes to its drafts; each of these must leave as normal mail.</summary>
    private const string Sent = "sent by the tool";
    private const string Typed = "typed in and sent from the window";
    private const string Revised = "revised by update_draft";
    private const string Resigned = "signature taken out and put back by update_draft";
    private const string Attached = "with a file attached";
    private const string Unsigned = "without a signature";
    private const string UnsignedRevised = "without a signature, revised by update_draft";
    private const string SignedLater = "without a signature, given one by update_draft";
    private const string ByDefault = "with the account's default signature";
    private const string ByHand = "made in Outlook's window, revised by update_draft";

    /// <summary>The controls: the harness's own steps, each with one thing left out or put in.</summary>
    private const string WithThePage = "control: with the Message page";
    private const string NotMarked = "control: the open mail not changed before the close";

    /// <summary>A reply or forward a person makes in Outlook's window and sends from it, without OutlookAI: how Outlook itself sends one.</summary>
    private const string Alone = "by hand, without OutlookAI";
    private const string AloneWithPicture = "by hand, without OutlookAI, a picture put in";

    /// <summary>By the steps of OutlookAI 3.1.0.325: the editor of a shown window, no page, saved by its close.</summary>
    private const string As325 = "by the steps of 3.1.0.325";
    private const string As325Unsigned = "by the steps of 3.1.0.325, without a signature";

    /// <summary>A rich-text draft a person made, sent as it is and after update_draft: looked at, held to nothing.</summary>
    private const string Rich = "a person's rich-text draft";
    private const string RichRevised = "a person's rich-text draft, revised by update_draft";

    private readonly LiveQ149Fixture _fixture;
    private readonly ITestOutputHelper _output;
    private readonly List<string> _rows = new();
    private readonly List<string> _wrong = new();
    private readonly SortedDictionary<string, (int Right, int All)> _tally = new(StringComparer.Ordinal);
    private Q149OutlookClient? _client;
    private DraftsOnTheWire? _wire;
    private Q149WindowWatch? _windows;
    private string _storeId = string.Empty;
    private string _htmlSource = string.Empty;
    private string _plainSource = string.Empty;
    private string _richSource = string.Empty;
    private string _scratch = string.Empty;
    private string _attached = string.Empty;
    private string _label = "wire-";

    /// <summary>What the mails to answer hold besides the shared words, from the top down: each sender's text and signature.</summary>
    private string[] _senders = Array.Empty<string>();
    private string _about = string.Empty;

    /// <summary>By the mail answered, the kind, and whether it holds a picture: whether Outlook sent a person's own one with a winmail.dat.</summary>
    private readonly Dictionary<(string Source, string Kind, bool Picture), bool> _alone = new();
    private int _mails;
    private int _failures;

    public LiveDraftOnTheWireTests(LiveQ149Fixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    private Q149Run Run => _fixture.Run;

    private MailService Service => _fixture.Service;

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "InteractiveDesktop")]
    [Trait("Requires", "Transport")]
    public void EachDraftOfTheProduct_LeavesAsNormalMail_WithAWindowAndWithout()
    {
        Measure("wire-", () =>
        {
            _htmlSource = Source(plain: false);
            _plainSource = Source(plain: true);
            WithAWindow();
            for (int start = 1; start <= 5; start++)
            {
                WithoutAWindow(start);
            }
        });
    }

    /// <summary>
    /// A reply, a reply to all and a forward of a plain-text and of a rich-text mail keep the mail they quote, below their text
    /// and their signature. Outlook marks no quoted mail in a plain-text draft, so until 2026-12-28 the text took its place (23
    /// of 23 read here). What Outlook puts in such a draft itself, and what it keeps of its marks when the draft is saved, goes
    /// to the output: nobody had looked at a rich-text one.
    /// </summary>
    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "InteractiveDesktop")]
    [Trait("Requires", "Transport")]
    public void AReplyOrForwardOfAPlainTextOrRichTextMail_KeepsTheMailItQuotes()
    {
        Measure("quote-", () =>
        {
            string[] kinds =
            {
                DraftsOnTheWire.PlainReply, DraftsOnTheWire.PlainReplyAll, DraftsOnTheWire.PlainForward,
                DraftsOnTheWire.RichReply, DraftsOnTheWire.RichReplyAll, DraftsOnTheWire.RichForward,
            };
            _htmlSource = Source(plain: false);
            _plainSource = Source(plain: true);
            _richSource = RichSource();
            foreach (string kind in new[] { DraftsOnTheWire.PlainReply, DraftsOnTheWire.PlainForward, DraftsOnTheWire.RichReply, DraftsOnTheWire.RichForward })
            {
                bool forward = kind.EndsWith(DraftsOnTheWire.Forward, StringComparison.Ordinal);
                Show("fresh " + kind, Q149Drafts.CreateDerivedWithoutInspector(Run, _client!, SourceOf(kind)!, _storeId, forward, "quote-fresh-" + kind).EntryId);
                DraftOutcome made = _wire!.Make(Service, kind, SourceOf(kind), "TOON" + Run.Marker, Run.TaggedSubject("quote-saved-" + kind));
                Run.Allow(made.EntryId);
                Show("saved by the product, " + kind, made.EntryId);
            }

            for (int round = 1; round <= 2; round++)
            {
                foreach (string kind in kinds)
                {
                    Mail("window", round, kind, Sent);
                    Mail("window", round, kind, Unsigned);
                    Mail("window", round, kind, Revised);
                }

                Mail("window", round, DraftsOnTheWire.PlainReply, UnsignedRevised);
                Mail("window", round, DraftsOnTheWire.RichReply, UnsignedRevised);
            }

            Mail("window", 1, DraftsOnTheWire.Reply, Sent);
            StartWithoutAWindow(state: "no window, start 1", place =>
            {
                Mail(place, 1, DraftsOnTheWire.PlainReply, Sent);
                Mail(place, 2, DraftsOnTheWire.RichReply, Sent);
                Mail(place, 3, DraftsOnTheWire.PlainForward, Unsigned);
            });
            StartWithoutAWindow(state: "no window, start 2", place =>
            {
                Mail(place, 1, DraftsOnTheWire.RichForward, Unsigned);
                Mail(place, 2, DraftsOnTheWire.PlainReplyAll, Sent);
            });
        });
    }

    /// <summary>
    /// A reply to a mail somebody wrote as Outlook rich text, and a forward of one, leave Outlook in the form in which a
    /// person's own do that OutlookAI had no hand in, and hold the text, the signature and the quoted mail. Of 22 drafts of
    /// the product 19 left with a winmail.dat (run 20261228-105600, commit 9904fcab), which Outlook decides; so the same ones
    /// made and sent by hand come first here, and then the same by 3.1.0.325's steps. They answer a rich-text mail among the sent mails, and one that was received.
    /// </summary>
    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "InteractiveDesktop")]
    [Trait("Requires", "Transport")]
    public void AReplyOrForwardOfARichTextMail_LeavesInTheFormAPersonsOwnDoes()
    {
        Measure("rich-", () =>
        {
            _richSource = RichSource();
            AsAPersonsOwn(" of a sent mail");
            string? received = ReceivedRichSource();
            Assert.True(received != null, "wire: Outlook received no rich-text mail, so a reply to a received one was not looked at");
            _richSource = received!;
            AsAPersonsOwn(" of a received mail");
        });
    }

    private void AsAPersonsOwn(string about)
    {
        _about = about;
        foreach (string how in new[] { Alone, AloneWithPicture, As325, As325Unsigned, Sent, Unsigned })
        {
            for (int round = 1; round <= 2; round++)
            {
                Mail("window", round, DraftsOnTheWire.RichReply, how);
                Mail("window", round, DraftsOnTheWire.RichForward, how);
            }
        }
    }

    /// <summary>
    /// The most ordinary mail there is: written and signed in Outlook, or an answer that was. Outlook sends its hidden mark of
    /// the signature along, and in an answer the one of the quoted mail, and neither is the draft's when that mail is answered:
    /// the new text and signature go above all of it, no update takes any of it, and the add-in's pane follows the same rule
    /// in a reply a person started. Which marks a fresh reply has, and where, goes to the output.
    /// </summary>
    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "InteractiveDesktop")]
    [Trait("Requires", "Transport")]
    [Trait("Requires", "LocalSignatures")]
    public void AReplyOrForwardOfAMailSignedInOutlook_KeepsItsSendersTextAndSignature()
    {
        Measure("sender-", () =>
        {
            using TestSignature first = TestSignature.Create(Run.Marker, "S1", withLink: true);
            using TestSignature second = TestSignature.Create(Run.Marker, "S2");
            string mail = SignedSource("EERSTE", first, answers: null);
            string answer = SignedSource("TWEEDE", second, answers: mail);
            string[] ofTheMail = { "EERSTE" + Run.Marker, Tail(first) };
            foreach ((string source, string about, string[] senders) in new[]
            {
                (mail, " to a signed mail", ofTheMail),
                (answer, " to a signed answer", new[] { "TWEEDE" + Run.Marker, Tail(second) }.Concat(ofTheMail).ToArray()),
            })
            {
                _htmlSource = source;
                _senders = senders;
                _about = about;
                Show("fresh reply" + about, Q149Drafts.CreateDerivedWithoutInspector(Run, _client!, source, _storeId, forward: false, "sender-fresh").EntryId);
                Show("fresh forward" + about, Q149Drafts.CreateDerivedWithoutInspector(Run, _client!, source, _storeId, forward: true, "sender-fresh").EntryId);
                AsThePaneWritesIt("reply" + about, forward: false);
                AsThePaneWritesIt("forward" + about, forward: true);
                foreach (string kind in new[] { DraftsOnTheWire.Reply, DraftsOnTheWire.ReplyAll, DraftsOnTheWire.Forward })
                {
                    Mail("window", 1, kind, Sent);
                    Mail("window", 1, kind, Unsigned);
                    Mail("window", 1, kind, Revised);
                }

                foreach (string how in new[] { UnsignedRevised, Resigned, SignedLater, ByHand })
                {
                    Mail("window", 1, DraftsOnTheWire.Reply, how);
                }

                WithADefaultSignature(() =>
                {
                    AsThePaneWritesIt("reply" + about + ", a default signature set", forward: false);
                    foreach (string kind in new[] { DraftsOnTheWire.Reply, DraftsOnTheWire.ReplyAll, DraftsOnTheWire.Forward })
                    {
                        Mail("window", 1, kind, ByDefault);
                    }
                });
            }

            StartWithoutAWindow(state: "no window, start 1", place =>
            {
                Mail(place, 1, DraftsOnTheWire.Reply, Sent);
                Mail(place, 2, DraftsOnTheWire.Forward, Unsigned);
                Mail(place, 3, DraftsOnTheWire.Reply, Revised);
            });
        });
    }

    private void Measure(string label, Action mails)
    {
        _label = label;
        if (!_fixture.Begin(_output))
        {
            return;
        }

        LiveComposeProbe.EnsureWindowedOutlook(Run.Settings, Run.Log);
        _scratch = Path.Combine(Path.GetTempPath(), "oai-wire-" + Run.Marker);
        Directory.CreateDirectory(_scratch);
        _attached = Path.Combine(_scratch, AttachedName);
        File.WriteAllText(_attached, "Inhoud van de bijlage.");
        using DraftsOnTheWire wire = new(Run.HubAddress, Run.Marker);
        _wire = wire;
        try
        {
            _client = Q149OutlookClient.Connect(new Stopwatch(), allowStart: false);
            _storeId = Q149Drafts.HubStoreId(Run, _client);
            mails();
        }
        finally
        {
            _windows?.Dispose();
            _client?.Dispose();
            _client = null;
            Say("WIRE sink: " + wire.SinkFacts);
            foreach (string row in _rows)
            {
                Say(row);
            }

            foreach ((string what, (int right, int all)) in _tally)
            {
                Say("TALLY " + what + ": " + right + " of " + all);
            }

            Directory.Delete(_scratch, recursive: true);
        }

        Assert.True(_wrong.Count == 0, string.Join(Environment.NewLine, _wrong));
    }

    private void WithAWindow()
    {
        for (int round = 1; round <= 10; round++)
        {
            foreach (string kind in DraftsOnTheWire.Kinds)
            {
                Mail("window", round, kind, Sent);
            }
        }

        for (int round = 1; round <= 3; round++)
        {
            foreach (string kind in DraftsOnTheWire.Kinds)
            {
                Mail("window", round, kind, Typed);
                Mail("window", round, kind, Revised);
            }

            Mail("window", round, DraftsOnTheWire.New, Attached);
            Mail("window", round, DraftsOnTheWire.Forward, Attached);
            Mail("window", round, DraftsOnTheWire.New, Resigned);
            Mail("window", round, DraftsOnTheWire.Reply, Resigned);
        }

        foreach (string kind in new[] { DraftsOnTheWire.New, DraftsOnTheWire.Reply })
        {
            Mail("window", 1, kind, WithThePage);
            Mail("window", 1, kind, NotMarked);
        }

        Mail("window", 1, DraftsOnTheWire.New, Rich);
        Mail("window", 1, DraftsOnTheWire.New, RichRevised);
    }

    /// <summary>
    /// One fresh start without a window, by the product itself: the first draft has its editor by the promotion, every
    /// later one directly. Each kind has the first place once, a new mail twice.
    /// </summary>
    private void WithoutAWindow(int start)
    {
        StartWithoutAWindow("no window, start " + start.ToString(CultureInfo.InvariantCulture), state =>
        {
            for (int i = 0; i < DraftsOnTheWire.Kinds.Count && _failures == 0; i++)
            {
                Mail(state, i + 1, DraftsOnTheWire.Kinds[(start - 1 + i) % DraftsOnTheWire.Kinds.Count], Sent);
            }

            if (_failures == 0)
            {
                Mail(state, 5, DraftsOnTheWire.New, Revised);
            }
        });
    }

    private void StartWithoutAWindow(string state, Action<string> mails)
    {
        _windows?.Dispose();
        _windows = null;
        _client?.Dispose();
        _client = null;
        _fixture.ReleaseService();
        _failures = 0;
        LiveComposeProbe.StopOutlook(Run.Settings, Run.Log);
        _ = Service.ListAccounts();
        using Q149ProcessWatch outlook = Q149ProcessWatch.AttachToTheOnlyOutlook(Stopwatch.StartNew())
            ?? throw new InvalidOperationException("wire: not exactly one OUTLOOK.EXE after a cold start");
        Assert.True(outlook.Embedding && ComposeSurface.CountUserVisibleWindows() == 0, "wire: the product's start of Outlook shows a window - this would not be a start without one");
        _windows = new Q149WindowWatch(outlook.Pid);
        _client = Q149OutlookClient.Connect(new Stopwatch(), allowStart: false);
        mails(state);
        Run.Log("wire: " + state + ": windows of Outlook a person could see at its end: " + ComposeSurface.CountUserVisibleWindows());
    }

    // ------------------------------------------------------------------ one mail

    private void Mail(string state, int round, string kind, string how)
    {
        if (_failures >= 6)
        {
            return;
        }

        int n = ++_mails;
        bool windowless = state != "window";
        string row = "ROW " + n + " | " + state + " | " + round + " | " + kind + _about + " | " + how + " | ";
        Q149Attempt attempt = new("WIRE", n);
        attempt.Set("state", state).Set("round", round).Set("kind", kind).Set("how", how);
        string token = "WIRE" + n.ToString("000", CultureInfo.InvariantCulture) + Run.Marker;
        string? wrong = null;
        try
        {
            (string entryId, string note, string? unlike) = Make(attempt, state, round, kind, how, token, _label + n.ToString("000", CultureInfo.InvariantCulture));
            row += note + " | ";
            if (how == NotMarked)
            {
                // The edit is not in the draft, and the product's own look at it says so: that is the control.
                wrong = Holds(entryId, token) ? "the edit was kept without the open mail being changed" : unlike;
                row += wrong ?? "not kept, and the product's look sees it";
                return;
            }

            SortedDictionary<string, string> made = Facts(entryId, export: round == 1 && how is Sent or WithThePage && !windowless ? "draft-" + n + "-" + kind : null);
            attempt.Set("draft", made);
            string? customForm = made.TryGetValue(CustomForm, out string? flag) && flag != "0" ? "the draft carries a form of its own (" + flag + ")" : null;
            (string subject, SinkMail? mail) = Leave(attempt, entryId, fromTheWindow: how is Typed or Alone or AloneWithPicture);
            WireMail? left = mail == null ? null : WireMail.Parse(mail.Raw);
            if (left != null)
            {
                Say("WIRERAW " + n + " " + Pack(mail!.Raw));
            }

            row += left == null ? "not read" : (left.HasTnef ? "WINMAIL.DAT" : "normal") + " | " + left.Root.Describe();
            attempt.Set("wire", left?.Root.Describe());
            wrong = left == null
                ? "no mail came to the sink"
                : how switch
                {
                    WithThePage => left.HasTnef ? null : "the control left without a winmail.dat: the reader proves nothing",
                    Rich or RichRevised => null,
                    Alone or AloneWithPicture => AsAPersonsOwn(left, kind, how == AloneWithPicture, first: true),
                    _ => string.Join("; ", new[] { unlike, customForm, WhatIsWrong(left, kind, token, signed: IsSigned(how) && !LosesItsSignature(kind, how)), Lacks(left, how, token), LacksOfTheSenders(left, how, token), AsAPersonsOwn(left, kind, IsSigned(how), first: false) }.Where(w => w != null)),
                };
            wrong = string.IsNullOrEmpty(wrong) ? null : wrong;
            string? arrived = Arrival(subject);
            if (arrived != null)
            {
                SortedDictionary<string, string> received = Facts(arrived, export: null);
                attempt.Set("received", received);
                row += " | received: " + string.Join(" ", received.Where(f => f.Key.StartsWith("attachment", StringComparison.Ordinal)).Select(f => f.Value));
            }

            row += left != null && LosesItsSignature(kind, how) ? " | " + DraftsOnTheWire.KnownFault(left) : string.Empty;
            row += wrong == null ? string.Empty : " | WRONG: " + wrong;
            _failures = 0;
        }
        catch (Exception ex) when (ex is not OutOfMemoryException)
        {
            _failures++;
            wrong = "FAILED " + ex.GetType().Name + ": " + ex.Message;
            row += wrong;
            if (!windowless)
            {
                Recover(ex);
            }
        }
        finally
        {
            string what = (windowless ? "no window" : state) + " | " + kind + _about + " | " + how;
            (int right, int all) = _tally.TryGetValue(what, out (int Right, int All) so) ? so : (0, 0);
            _tally[what] = (right + (wrong == null ? 1 : 0), all + 1);
            if (wrong != null)
            {
                _wrong.Add(row);
            }

            _rows.Add(row);
            attempt.Set("wrong", wrong);
            Run.Write(attempt);
        }
    }

    /// <summary>
    /// The case that has <see cref="DraftsOnTheWire.KnownFault"/>: it is held to everything but the signature (9 of 9 lost it
    /// on 2026-12-28). A rich-text draft keeps Outlook's marks when it is saved, and with them its signature (6 of 6).
    /// </summary>
    private static bool LosesItsSignature(string kind, string how)
    {
        return how == Revised && DraftsOnTheWire.IsPlain(kind);
    }

    /// <summary>
    /// Whether a draft left as a person's own of the same kind did, with a winmail.dat or without: the
    /// <paramref name="first"/> one made by hand says how, and a run without one asks nothing.
    /// </summary>
    private string? AsAPersonsOwn(WireMail left, string kind, bool picture, bool first)
    {
        if (!_alone.TryGetValue((_about, kind, picture), out bool tnef))
        {
            if (first)
            {
                _alone[(_about, kind, picture)] = left.HasTnef;
            }

            return null;
        }

        return tnef == left.HasTnef ? null : left.HasTnef ? "it left with a winmail.dat, and the one made by hand without" : "it left without a winmail.dat, and the one made by hand with one";
    }

    /// <summary>
    /// The rule every draft is held to (<see cref="DraftsOnTheWire.WhatIsWrong"/>), and for a rich-text one what is ours of it:
    /// the text, the signature and the quoted mail, each once and in that order, and no word of OutlookAI's own. That it left
    /// with a winmail.dat, as 19 of 22 did, is Outlook's doing (<see cref="AReplyOrForwardOfARichTextMail_LeavesInTheFormAPersonsOwnDoes"/>).
    /// </summary>
    private static string? WhatIsWrong(WireMail left, string kind, string token, bool signed)
    {
        if (!DraftsOnTheWire.IsRich(kind))
        {
            return DraftsOnTheWire.WhatIsWrong(left, kind, token, signed);
        }

        string sender = Regex.Match(left.Header("from") ?? string.Empty, "^\\s*\"?([^\"<]*?)\"?\\s*<").Groups[1].Value;
        IEnumerable<string> named = left.Root.All().Where(p => p.Parts.Count == 0 && NamesOutlookAi(p, sender)).Select(p => "OutlookAI is named in the part " + p.Describe());
        string? words = DraftsOnTheWire.NotOnceInOrder(
            DraftsOnTheWire.PlainTextOf(left),
            (signed ? new[] { token, DraftsOnTheWire.SignatureWord } : new[] { token }).Append(DraftsOnTheWire.QuotedWords).ToArray());
        string wrong = string.Join("; ", named.Prepend(words).Where(w => w != null));
        return wrong.Length == 0 ? null : wrong;
    }

    /// <summary>
    /// Whether a part names OutlookAI beside the tag, the signature's text and the sender's name, which the test wrote. A
    /// winmail.dat has its texts in one byte a letter and in two, and the first words of the mail once more without spaces
    /// (Outlook's mark for a rich-text body), so only the letters are looked at.
    /// </summary>
    private static bool NamesOutlookAi(WireMailPart part, string sender)
    {
        string letters = string.Concat(part.Bytes.Where(b => b is > 32 and < 127).Select(b => (char)b));
        foreach (string own in new[] { sender.Replace(" ", string.Empty, StringComparison.Ordinal), "OutlookAI-McpTest", "OutlookAIMCP" }.Where(o => o.Length > 0))
        {
            letters = letters.Replace(own, string.Empty, StringComparison.OrdinalIgnoreCase);
        }

        return letters.Contains("OutlookAI", StringComparison.OrdinalIgnoreCase);
    }

    private static bool IsSigned(string how) => how is not (Unsigned or UnsignedRevised or As325Unsigned);

    private static bool IsRevised(string how) => how is Revised or UnsignedRevised;

    /// <summary>What this row alone asks of the mail, beside the rule every draft is held to.</summary>
    private static string? Lacks(WireMail left, string how, string token)
    {
        return how switch
        {
            Typed when !left.TextHolds(TypedByHand.Trim()) => "what was typed in the window is not in it",
            Revised or UnsignedRevised or ByHand when left.TextHolds("eerst" + token) => "the text update_draft replaced is still in it",
            Attached when !left.Root.All().Any(p => p.Name == AttachedName && p.Bytes.Length > 0) => "the attached file is not in it",
            Unsigned when left.TextHolds(DraftsOnTheWire.SignatureWord) => "a signature nobody asked for is in it",
            _ => null,
        };
    }

    /// <summary>The text, the draft's own signature and all that the mail's senders wrote and signed: each once, in that order.</summary>
    private string? LacksOfTheSenders(WireMail left, string how, string token) => _senders.Length == 0
        ? null
        : DraftsOnTheWire.NotOnceInOrder(
            DraftsOnTheWire.PlainTextOf(left),
            new[] { token }.Concat(IsSigned(how) ? new[] { DraftsOnTheWire.SignatureWord } : Array.Empty<string>()).Concat(_senders).ToArray());

    /// <summary>After a failed mail: a client whose thread is stuck is left alone, and an Outlook that is gone is started again.</summary>
    private void Recover(Exception failure)
    {
        try
        {
            bool gone = LiveOutlookRestart.OutlookProcessCount() == 0;
            Run.Log("wire: " + failure.GetType().Name + "; Outlook " + (gone ? "is gone" : "runs") + ", windows: " + string.Join("; ", Q149Native.DescribeVisibleOutlookWindows()));
            _ = Q149Native.CloseVisibleOutlookDialogs();
            if (failure is not TimeoutException)
            {
                _client?.Dispose();
            }

            _fixture.ReleaseService();
            LiveComposeProbe.EnsureWindowedOutlook(Run.Settings, Run.Log);
            _client = Q149OutlookClient.Connect(new Stopwatch(), allowStart: false);
        }
        catch (Exception ex) when (ex is not OutOfMemoryException)
        {
            Run.Log("wire: not recovered (" + ex.GetType().Name + ": " + ex.Message + ")");
            _failures = 99;
        }
    }

    // ------------------------------------------------------------------ making a draft

    private string? SourceOf(string kind) =>
        DraftsOnTheWire.IsPlain(kind) ? _plainSource : DraftsOnTheWire.IsRich(kind) ? _richSource : kind == DraftsOnTheWire.New ? null : _htmlSource;

    /// <summary>The draft, a note for its row, and what about its making was not as it should be.</summary>
    private (string EntryId, string Note, string? Unlike) Make(Q149Attempt attempt, string state, int round, string kind, string how, string token, string label)
    {
        string? source = SourceOf(kind);
        if (how is WithThePage or NotMarked)
        {
            string draft = kind == DraftsOnTheWire.New
                ? Q149Drafts.CreateTaggedDraft(Run, _client!, label, htmlBody: null, addressToHub: true).EntryId
                : Q149Drafts.CreateDerivedWithoutInspector(Run, _client!, source!, _storeId, forward: false, label).EntryId;
            bool kept = WriteThroughWord(draft, kind, token, page: how == WithThePage);
            return (draft, "the product's look: " + (kept ? "kept" : "not kept"), kept == (how == WithThePage) ? null : "the product's look at the saved draft is wrong: " + (kept ? "kept" : "not kept"));
        }

        if (how is Rich or RichRevised)
        {
            string draft = Q149Drafts.CreateTaggedDraft(Run, _client!, label, htmlBody: null, addressToHub: true).EntryId;
            MakeRichText(draft, "Tekst van een mens " + token);
            if (how == RichRevised)
            {
                LiveStoreWriteGuard.Assert(Run.Hub, StoreWriteKind.Draft, "wire update_draft");
                UpdateDraftOutcome update = Service.UpdateDraft(draft, bodyHtml: DraftsOnTheWire.Body(kind, token).Html, display: false);
                Run.Allow(update.EntryId);
                return (update.EntryId, "placed by " + update.BodyPlacement, null);
            }

            return (draft, "as it was made", null);
        }

        if (how == ByHand)
        {
            string draft = StartedByHand(source!, "eerst" + token);
            Show("a person's own reply" + _about + ", saved", draft);
            LiveStoreWriteGuard.Assert(Run.Hub, StoreWriteKind.Draft, "wire update_draft");
            UpdateDraftOutcome update = Service.UpdateDraft(draft, bodyHtml: DraftsOnTheWire.Body(kind, token).Html, signature: _wire!.Signature.Name, display: false);
            Run.Allow(update.EntryId);
            return (update.EntryId, "placed by " + update.BodyPlacement, null);
        }

        if (how is Alone or AloneWithPicture)
        {
            return (StartedByHand(source!, "Van een mens " + token + " ", kind.EndsWith(DraftsOnTheWire.Forward, StringComparison.Ordinal), how == AloneWithPicture ? SignaturePicture : null), "by hand", null);
        }

        if (how is As325 or As325Unsigned)
        {
            return (WriteAs325(source!, kind, token, IsSigned(how)), "as 3.1.0.325", null);
        }

        int shows = _windows?.Shows ?? 0;
        int foreground = _windows?.ForegroundToOutlook ?? 0;
        long mark = _person?.TakeForeground() == true ? _person.Mark() : 0;
        DraftOutcome made = _wire!.Make(
            Service, kind, source, IsRevised(how) ? "eerst" + token : token, Run.TaggedSubject(label), how == Attached ? new[] { _attached } : null,
            IsSigned(how) && how != SignedLater, how == ByDefault);
        Run.Allow(made.EntryId);
        string entryId = made.EntryId;
        string? placement = made.BodyPlacement;
        if (IsRevised(how))
        {
            (string? text, string? html) = DraftsOnTheWire.Body(kind, token);
            LiveStoreWriteGuard.Assert(Run.Hub, StoreWriteKind.Draft, "wire update_draft");
            UpdateDraftOutcome update = Service.UpdateDraft(entryId, body: text, bodyHtml: html, display: false);
            entryId = update.EntryId;
            placement = placement == "wordEditor" ? update.BodyPlacement : placement;
        }
        else if (how == Resigned)
        {
            LiveStoreWriteGuard.Assert(Run.Hub, StoreWriteKind.Draft, "wire update_draft");
            UpdateDraftOutcome without = Service.UpdateDraft(entryId, signature: "none", display: false);
            Assert.False(Holds(without.EntryId, DraftsOnTheWire.SignatureWord), "wire: update_draft left the signature in");
            entryId = Service.UpdateDraft(without.EntryId, signature: _wire.Signature.Name, display: false).EntryId;
        }
        else if (how == SignedLater)
        {
            LiveStoreWriteGuard.Assert(Run.Hub, StoreWriteKind.Draft, "wire update_draft");
            entryId = Service.UpdateDraft(entryId, signature: _wire.Signature.Name, display: false).EntryId;
        }

        Run.Allow(entryId);
        List<string> unlike = new();
        if (placement != "wordEditor")
        {
            unlike.Add("the text went in by " + (placement ?? "nothing") + " (" + (made.ComposeSurfaceError ?? "no reason given") + ")");
        }

        if (_windows == null)
        {
            attempt.Set("placement", placement).Set("signatureApplied", made.SignatureApplied).Set("composeError", made.ComposeSurfaceError);
            return (entryId, "direct", unlike.Count == 0 ? null : string.Join("; ", unlike));
        }

        // A window shown at the very end of the compose reaches the watch's own message loop a moment later.
        Thread.Sleep(300);
        shows = _windows.Shows - shows;
        foreground = _windows.ForegroundToOutlook - foreground;
        bool promoted = made.ComposeSurfacePromoted == true;
        if (promoted != (round == 1))
        {
            unlike.Add(state + ", draft " + round + ": " + (promoted ? "promoted again" : "not promoted"));
        }

        if (round > 1 && shows > 0)
        {
            unlike.Add(shows + " window(s) shown for a draft after the first");
        }

        attempt.Set("placement", placement).Set("signatureApplied", made.SignatureApplied).Set("composeError", made.ComposeSurfaceError)
            .Set("promoted", promoted).Set("windowShows", shows).Set("foregroundToOutlook", foreground);
        return (
            entryId,
            (promoted ? "promoted" : "direct") + ", windows shown " + shows + ", foreground taken " + foreground + Away(mark),
            unlike.Count == 0 ? null : string.Join("; ", unlike));
    }

    /// <summary>
    /// The product's own steps on a saved draft - the editor read directly, signature, text, pictures embedded - but closed
    /// without <see cref="DraftEdit.MarkChanged"/>, and with <paramref name="page"/> after adding Outlook's "Message" page, as
    /// OutlookAI did until 2026-12-28. Gives what the product's look at the saved draft says of it.
    /// </summary>
    private bool WriteThroughWord(string entryId, string kind, string token, bool page)
    {
        Q149Drafts.Refuse(Q149ProbeGuards.RefuseEntryId(entryId, Run.Created));
        LiveStoreWriteGuard.Assert(Run.Hub, StoreWriteKind.Draft, "wire draft through Word");
        (_, string? html) = DraftsOnTheWire.Body(kind, token);
        return _client!.Run((_, ns) =>
        {
            dynamic? item = null;
            dynamic? inspector = null;
            object? document = null;
            dynamic? stored = null;
            bool closed = false;
            try
            {
                item = ns.GetItemFromID(entryId, _storeId);
                Q149Drafts.RequireOwnUnsentDraft(Run, item);
                string storedBefore = (string)item.Body;
                inspector = item.GetInspector;
                if (page)
                {
                    AddThePage(inspector);
                }

                document = ComposeSurface.ReadEditorDirectly((object)inspector, out string? error)
                    ?? throw new InvalidOperationException("wire: no editor (" + error + ")");
                string wordBefore = ComposeDocument.ReadWholeText(document);
                (bool applied, string? signatureError) = ComposeDocument.ApplySignature(document, _wire!.Signature.FilePath);
                Assert.True(applied, "wire: the signature did not go in: " + signatureError);
                (bool written, string? writeError) = ComposeDocument.WriteDraftHtml(document, html!, replaceToEndWhenNoBoundary: true);
                Assert.True(written, "wire: the text did not go in: " + writeError);
                _ = ComposeDocument.EmbedLinkedPictures(document);
                string wordAfter = ComposeDocument.ReadWholeText(document);
                inspector.Close(LiveComposeProbe.OlSave);
                closed = true;
                stored = ns.GetItemFromID(entryId, _storeId);
                return DraftEdit.WasKept(wordBefore, wordAfter, storedBefore, (string)stored.Body);
            }
            finally
            {
                if (!closed && inspector != null)
                {
                    try
                    {
                        inspector!.Close(LiveComposeProbe.OlDiscard);
                    }
                    catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                    {
                    }
                }

                Q149Com.Release((object?)stored);
                Q149Com.Release(document);
                Q149Com.Release((object?)inspector);
                Q149Com.Release((object?)item);
            }
        });
    }

    /// <summary>
    /// A reply or forward by the steps OutlookAI 3.1.0.325 took: the fresh one, never saved, its window shown for the editor,
    /// the signature, the text, the pictures embedded, and saved by the window's close.
    /// <para>
    /// PROMOTED ON PURPOSE: that is how 3.1.0.325 had its editor, and this is the comparison with it.
    /// </para>
    /// </summary>
    private string WriteAs325(string source, string kind, string token, bool signed)
    {
        Q149Drafts.Refuse(Q149ProbeGuards.RefuseEntryId(source, Run.Created));
        LiveStoreWriteGuard.Assert(Run.Hub, StoreWriteKind.Draft, "wire draft as 3.1.0.325 wrote it");
        bool forward = kind.EndsWith(DraftsOnTheWire.Forward, StringComparison.Ordinal);
        string entryId = _client!.Run((_, ns) =>
        {
            dynamic? item = null;
            dynamic? derived = null;
            dynamic? inspector = null;
            object? document = null;
            bool closed = false;
            try
            {
                item = ns.GetItemFromID(source, _storeId);
                derived = forward ? item.Forward() : item.Reply();
                Q149Drafts.Refuse(Q149ProbeGuards.RefuseSubject((string?)derived.Subject, Run.Marker));
                Q149Drafts.SetSendUsingHub(ns, derived, Run.HubAddress);
                if (forward)
                {
                    dynamic recipients = derived.Recipients;
                    Q149Com.Release((object)recipients.Add(Run.HubAddress));
                    _ = recipients.ResolveAll();
                    Q149Com.Release((object)recipients);
                }

                inspector = derived.GetInspector;
                document = ComposeSurface.PromoteForWordEditor((object)inspector, out string? error)
                    ?? throw new InvalidOperationException("wire: no editor (" + error + ")");
                if (signed)
                {
                    Assert.Equal((true, null), ComposeDocument.ApplySignature(document, _wire!.Signature.FilePath));
                }

                string? text = DraftsOnTheWire.Body(kind, token).Text;
                Assert.Equal((true, null), ComposeDocument.WriteDraftText(document, text!, DraftTextLayout.LineBreaks, replaceToEndWhenNoBoundary: false));
                _ = ComposeDocument.EmbedLinkedPictures(document);
                inspector.Close(LiveComposeProbe.OlSave);
                closed = true;
                return (string)derived.EntryID;
            }
            finally
            {
                if (!closed && inspector != null)
                {
                    try
                    {
                        inspector!.Close(LiveComposeProbe.OlDiscard);
                    }
                    catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                    {
                    }
                }

                Q149Com.Release(document);
                Q149Com.Release((object?)inspector);
                Q149Com.Release((object?)derived);
                Q149Com.Release((object?)item);
            }
        });
        Run.Allow(entryId);
        return entryId;
    }

    private static void AddThePage(dynamic inspector)
    {
        object pages = inspector.ModifiedFormPages;
        try
        {
            Q149Com.Release((object)((dynamic)pages).Add("Message"));
        }
        finally
        {
            Q149Com.Release(pages);
        }
    }

    private void MakeRichText(string entryId, string text)
    {
        Q149Drafts.Refuse(Q149ProbeGuards.RefuseEntryId(entryId, Run.Created));
        LiveStoreWriteGuard.Assert(Run.Hub, StoreWriteKind.Draft, "wire rich-text draft");
        _ = _client!.Run<object?>((_, ns) =>
        {
            dynamic? item = null;
            try
            {
                item = ns.GetItemFromID(entryId, _storeId);
                Q149Drafts.RequireOwnUnsentDraft(Run, item);
                item.BodyFormat = 3; // olFormatRichText
                item.Body = text;
                item.Save();
                return null;
            }
            finally
            {
                Q149Com.Release((object?)item);
            }
        });
    }

    // ------------------------------------------------------------------ sending and reading what left

    private (string Subject, SinkMail? Left) Leave(Q149Attempt attempt, string entryId, bool fromTheWindow)
    {
        Q149Drafts.Refuse(Q149ProbeGuards.RefuseEntryId(entryId, Run.Created));
        string subject = _client!.Run((_, ns) =>
        {
            dynamic? item = null;
            try
            {
                item = ns.GetItemFromID(entryId, _storeId);
                Q149Drafts.RequireOwnUnsentDraft(Run, item);
                Q149Drafts.Refuse(Q149ProbeGuards.RefuseRecipients(Q149Drafts.ReadRecipients(item), Run.HubAddress));
                return (string)item.Subject;
            }
            finally
            {
                Q149Com.Release((object?)item);
            }
        });
        return (subject, fromTheWindow
            ? _wire!.Catch(() => attempt.Set("sentBy", _client.Run((_, ns) => SendFromTheWindow((object)ns, entryId))))
            : _wire!.Send(Service, entryId));
    }

    /// <summary>
    /// As a person sends: the draft opened in Outlook's own window, something typed at the insertion point, and the
    /// window's Send button pressed. Says how it went.
    /// </summary>
    private string SendFromTheWindow(object nameSpace, string entryId)
    {
        dynamic ns = nameSpace;
        dynamic? item = null;
        dynamic? inspector = null;
        object? document = null;
        dynamic? windows = null;
        dynamic? typing = null;
        dynamic? selection = null;
        dynamic? bars = null;
        try
        {
            item = ns.GetItemFromID(entryId, _storeId);
            Q149Drafts.RequireOwnUnsentDraft(Run, item);
            item.Display(false);
            inspector = item.GetInspector;
            Q149EditorRead read = Q149Editor.ReadEditor((object)inspector, 10_000, 250);
            document = read.Document ?? throw new InvalidOperationException("wire: no editor in the window (" + Q149Editor.DescribeRead(read) + ")");
            windows = ((dynamic)document).Windows;
            typing = windows.Item(1);
            selection = typing.Selection;
            selection.TypeText(TypedByHand);
            PumpedStaRunner.PumpedWait(300);
            string how;
            try
            {
                bars = inspector.CommandBars;
                bars.ExecuteMso("SendDefault");
                how = "the window's Send button";
            }
            catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
            {
                how = "the item's Send, the button refused (" + OutlookComSession.DescribeComFailure(ex) + ")";
                item.Send();
                return how;
            }

            PumpedStaRunner.PumpedWait(1500);
            if (StillADraft((object)item))
            {
                item.Send();
                how += ", which did nothing within 1.5 s, then the item's Send";
            }

            return how;
        }
        finally
        {
            Q149Com.Release((object?)bars);
            Q149Com.Release((object?)selection);
            Q149Com.Release((object?)typing);
            Q149Com.Release((object?)windows);
            Q149Com.Release(document);
            Q149Com.Release((object?)inspector);
            Q149Com.Release((object?)item);
        }
    }

    private static bool StillADraft(object item)
    {
        try
        {
            return !(bool)((dynamic)item).Sent && !(bool)((dynamic)item).Submitted;
        }
        catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
        {
            // The item went with its send.
            return false;
        }
    }

    // ------------------------------------------------------------------ reading items

    /// <summary>The next mail of this run in the hub's Inbox with <paramref name="subject"/> that no earlier row had; null after two minutes.</summary>
    private string? Arrival(string subject)
    {
        LiveWaitBudget wait = LiveWaitBudget.OfSeconds(120);
        for (int polls = 0; wait.HasTimeLeft; polls++)
        {
            LiveInboxArrival.NudgeIfDue(polls);
            string? found = Newest(LiveComposeProbe.Inbox, "[ReceivedTime]", subject);
            if (found != null)
            {
                Run.Allow(found);
                return found;
            }

            Thread.Sleep(700);
        }

        return null;
    }

    /// <summary>READ-ONLY: of the eight newest items of a hub folder, the first with exactly this subject that the run has not recorded yet.</summary>
    private string? Newest(int folder, string by, string subject)
    {
        Q149Drafts.Refuse(Q149ProbeGuards.RefuseSubject(subject, Run.Marker));
        return _client!.Run((_, ns) =>
        {
            dynamic? store = null;
            dynamic? place = null;
            dynamic? items = null;
            dynamic? item = null;
            try
            {
                store = Q149Drafts.FindStore(ns, Run.Hub);
                place = store!.GetDefaultFolder(folder);
                items = place.Items;
                items.Sort(by, true);
                item = items.GetFirst();
                for (int i = 0; item != null && i < 8; i++)
                {
                    if (string.Equals((string?)item!.Subject, subject, StringComparison.Ordinal))
                    {
                        string entryId = (string)item.EntryID;
                        if (!Run.Created.Contains(entryId, StringComparer.OrdinalIgnoreCase))
                        {
                            return entryId;
                        }
                    }

                    Q149Com.Release((object?)item);
                    item = items.GetNext();
                }

                return null;
            }
            finally
            {
                Q149Com.Release((object?)item);
                Q149Com.Release((object?)items);
                Q149Com.Release((object?)place);
                Q149Com.Release((object?)store);
            }
        });
    }

    private bool Holds(string entryId, string token)
    {
        return _client!.Run((_, ns) =>
        {
            dynamic? item = null;
            try
            {
                item = ns.GetItemFromID(entryId, _storeId);
                return ((string?)item.Body ?? string.Empty).Contains(token, StringComparison.Ordinal);
            }
            finally
            {
                Q149Com.Release((object?)item);
            }
        });
    }

    /// <summary>
    /// READ-ONLY: what an item of this run holds that could decide how it leaves - its class, its body's format, its
    /// attachments, and every named property of Outlook's common set from 0x8500 to 0x85FF that is there, by id and
    /// type. With <paramref name="export"/> a copy of it saved as a file goes to the output, for a reading of every property.
    /// </summary>
    private SortedDictionary<string, string> Facts(string entryId, string? export)
    {
        string file = Path.Combine(_scratch, (export ?? "none") + ".msg");
        SortedDictionary<string, string> facts = _client!.Run((_, ns) =>
        {
            dynamic? item = null;
            SortedDictionary<string, string> read = new(StringComparer.Ordinal);
            try
            {
                item = ns.GetItemFromID(entryId, _storeId);
                Q149Drafts.Refuse(Q149ProbeGuards.RefuseSubject((string?)item.Subject, Run.Marker));
                read["class"] = (string)item.MessageClass;
                read["bodyFormat"] = ((int)item.BodyFormat).ToString(CultureInfo.InvariantCulture);
                read["size"] = ((int)item.Size).ToString(CultureInfo.InvariantCulture);
                List<(string Key, string Name)> asked = new();
                foreach (string tag in new[] { "10160003", "59090003", "59020003", "0E070003" })
                {
                    asked.Add(("tag " + tag, Tag + tag));
                }

                for (int id = 0x8500; id <= 0x85FF; id++)
                {
                    foreach (string type in new[] { "000B", "0003", "0102", "001F" })
                    {
                        string key = id.ToString("X4", CultureInfo.InvariantCulture) + type;
                        asked.Add(("0x" + key, Common + key));
                    }
                }

                ReadProperties((object)item, asked, read);
                ReadAttachments((object)item, read);
                if (export != null)
                {
                    try
                    {
                        item.SaveAs(file, 9); // olMSGUnicode
                    }
                    catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                    {
                        read["export"] = OutlookComSession.DescribeComFailure(ex);
                    }
                }

                return read;
            }
            finally
            {
                Q149Com.Release((object?)item);
            }
        });
        if (export != null && File.Exists(file))
        {
            Say("WIREMSG " + export + " " + Pack(File.ReadAllBytes(file)));
        }

        return facts;
    }

    private static void ReadProperties(object owner, List<(string Key, string Name)> asked, SortedDictionary<string, string> read)
    {
        dynamic accessor = ((dynamic)owner).PropertyAccessor;
        try
        {
            foreach ((string Key, string Name)[] some in asked.Chunk(64))
            {
                object? answer;
                try
                {
                    answer = accessor.GetProperties(some.Select(a => (object)a.Name).ToArray());
                }
                catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                {
                    read["unread " + some[0].Key] = OutlookComSession.DescribeComFailure(ex);
                    continue;
                }

                if (answer is not Array values)
                {
                    read["unread " + some[0].Key] = "answered " + (answer?.GetType().Name ?? "nothing");
                    continue;
                }

                int at = values.GetLowerBound(0);
                foreach ((string key, _) in some)
                {
                    string? value = values.GetValue(at++) switch
                    {
                        bool flag => flag ? "true" : "false",
                        int number when (number & unchecked((int)0xFFFF0000)) is unchecked((int)0x80040000) or unchecked((int)0x80070000) or unchecked((int)0x80020000) => null,
                        int number => number.ToString(CultureInfo.InvariantCulture),
                        byte[] bytes => bytes.Length + " bytes " + Convert.ToHexString(SHA256.HashData(bytes))[..8],
                        string text => text.Length == 0 ? "empty text" : "text of " + text.Length,
                        null => null,
                        object other => other.GetType().Name,
                    };
                    if (value != null)
                    {
                        read[key] = value;
                    }
                }
            }
        }
        finally
        {
            Q149Com.Release((object)accessor);
        }
    }

    private static void ReadAttachments(object item, SortedDictionary<string, string> read)
    {
        dynamic attachments = ((dynamic)item).Attachments;
        try
        {
            for (int i = 1; i <= (int)attachments.Count; i++)
            {
                dynamic attachment = attachments[i];
                try
                {
                    SortedDictionary<string, string> of = new(StringComparer.Ordinal);
                    ReadProperties(
                        (object)attachment,
                        new List<(string, string)> { ("hidden", Tag + "7FFE000B"), ("flags", Tag + "37140003"), ("cid", Tag + "3712001F"), ("mime", Tag + "370E001F"), ("method", Tag + "37050003"), ("rendering", Tag + "37090102") },
                        of);
                    read["attachment" + i] = "[" + NameOf((object)attachment) + " " + (int)attachment.Size + " bytes; "
                        + string.Join("; ", of.Select(f => f.Key + " " + f.Value)) + "]";
                }
                finally
                {
                    Q149Com.Release((object)attachment);
                }
            }
        }
        finally
        {
            Q149Com.Release((object)attachments);
        }
    }

    /// <summary>An attachment's file name; a picture in a rich-text mail is an object of its own to Outlook, which has none.</summary>
    private static string NameOf(object attachment)
    {
        try
        {
            return (string)((dynamic)attachment).FileName;
        }
        catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
        {
            return "(no file name)";
        }
    }

    // ------------------------------------------------------------------ shared

    /// <summary>A mail to reply to and to forward, sent to the hub and received.</summary>
    private string Source(bool plain)
    {
        string subject = Run.TaggedSubject(plain ? "wire-source-plain" : "wire-source-html");
        _ = LiveOutlookTestMailer.SendSelfMail(Run.HubAddress, subject, DraftsOnTheWire.QuotedWords + " " + Run.Marker + "\r\nTweede regel.", attachmentPath: null, plainText: plain);
        return Arrival(subject) ?? throw new TimeoutException("wire: the mail to reply to did not arrive");
    }

    /// <summary>
    /// A rich-text mail, sent to the hub: the copy that stays with the sent mails, because Outlook turns the one it hands to
    /// a mail server into HTML. Its last line is a signature under Outlook's own mark, as a sender with Outlook has one.
    /// </summary>
    private string RichSource()
    {
        string subject = Run.TaggedSubject("quote-source-rich");
        string draft = Q149Drafts.CreateTaggedDraft(Run, _client!, "quote-source-rich", htmlBody: null, addressToHub: true).EntryId;
        MakeRichText(draft, DraftsOnTheWire.QuotedWords + " " + Run.Marker + "\r\nTweede regel.\r\nAfzender Voorbeeld");
        MarkTheLastLineAsASignature(draft);
        Show("the rich-text mail before it is sent", draft);
        _ = Leave(new Q149Attempt("WIRE", 0), draft, fromTheWindow: false);
        _ = Arrival(subject) ?? throw new TimeoutException("wire: the rich-text mail did not arrive");
        string sent = SentCopy(draft, subject) ?? throw new TimeoutException("wire: no sent copy of the rich-text mail");
        Assert.Equal("3", Facts(sent, export: null)["bodyFormat"]);
        return sent;
    }

    /// <summary>
    /// A rich-text mail that was received: a person's own reply to the first one with a picture, sent to the hub. Null when it
    /// arrived in another format.
    /// </summary>
    private string? ReceivedRichSource()
    {
        string draft = StartedByHand(_richSource, "Van een mens. ", forward: false, SignaturePicture);
        (string subject, _) = Leave(new Q149Attempt("WIRE", 0), draft, fromTheWindow: true);
        string arrived = Arrival(subject) ?? throw new TimeoutException("wire: the rich-text mail to answer did not arrive");
        string format = Facts(arrived, export: null)["bodyFormat"];
        Say("SOURCE a person's own reply to a rich-text mail, received: format " + format);
        return format == "3" ? arrived : null;
    }

    /// <summary>The picture of the run's signature.</summary>
    private string SignaturePicture => Path.Combine(Path.GetDirectoryName(_wire!.Signature.FilePath)!, _wire.Signature.Name + "_files", "sigimg.png");

    /// <summary>
    /// A mail to answer that was written and signed as OutlookAI and Outlook do it - Word's own HTML, with its picture and
    /// Outlook's hidden marks - then sent to the hub and received: a new mail, or an answer to <paramref name="answers"/>.
    /// </summary>
    private string SignedSource(string word, TestSignature signature, string? answers)
    {
        string label = "sender-source-" + word;
        string draft = answers == null
            ? Q149Drafts.CreateTaggedDraft(Run, _client!, label, htmlBody: null, addressToHub: true).EntryId
            : Q149Drafts.CreateDerivedWithoutInspector(Run, _client!, answers, _storeId, forward: false, label).EntryId;
        LiveStoreWriteGuard.Assert(Run.Hub, StoreWriteKind.Draft, "wire signed mail");
        _ = WithDocument(draft, save: true, document =>
        {
            _ = answers != null && UnmarkedQuote.MarkWhatIsThere(document);
            Assert.Equal((true, null), ComposeDocument.ApplySignature(document, signature.FilePath));
            Assert.Equal((true, null), ComposeDocument.WriteDraftHtml(
                document, "<p>" + DraftsOnTheWire.QuotedWords + " " + word + Run.Marker + "</p><p>Tweede regel.</p>", replaceToEndWhenNoBoundary: true));
            _ = ComposeDocument.EmbedLinkedPictures(document);
            return string.Empty;
        });
        Show("the mail " + word + " before it is sent", draft);
        (string subject, _) = Leave(new Q149Attempt("WIRE", 0), draft, fromTheWindow: false);
        string arrived = Arrival(subject) ?? throw new TimeoutException("wire: the signed mail did not arrive");
        string html = HtmlOf(arrived);
        Say("SOURCE " + word + " as it arrived: " + MarksIn(html));
        Assert.True(html.Contains(ComposeDocument.SignatureBookmark, StringComparison.Ordinal), "wire: the mail to answer arrived without the mark of its signature, so nothing here would show what a reply does with it");
        return arrived;
    }

    /// <summary>The last word of a test signature, which no other text of the run has.</summary>
    private static string Tail(TestSignature signature) => signature.BodyMarker[(signature.BodyMarker.LastIndexOf(' ') + 1)..];

    /// <summary>Outlook's hidden marks in a mail's HTML, in the order they stand.</summary>
    private static string MarksIn(string html) =>
        string.Join(" ", Regex.Matches(html, "name=\"?(_[A-Za-z_]+)").Select(m => m.Groups[1].Value + " at " + m.Index)) + " of " + html.Length;

    private string HtmlOf(string entryId)
    {
        Q149Drafts.Refuse(Q149ProbeGuards.RefuseEntryId(entryId, Run.Created));
        return _client!.Run((_, ns) =>
        {
            dynamic? item = null;
            try
            {
                item = ns.GetItemFromID(entryId, _storeId);
                return (string?)item.HTMLBody ?? string.Empty;
            }
            finally
            {
                Q149Com.Release((object?)item);
            }
        });
    }

    /// <summary>
    /// The add-in's pane in a reply or forward a person has just started: its own steps on the document of Outlook's open
    /// window, a text, a signature and a second text, each of which must leave all that the senders wrote. Never saved.
    /// </summary>
    private void AsThePaneWritesIt(string what, bool forward)
    {
        const string text = "PANEELTEKST";
        string own = _wire!.Signature.FilePath;
        _ = InAFreshWindow(_htmlSource, forward, document =>
        {
            Say("DOC in Outlook's window, " + what + " | " + Describe(document));
            foreach ((string step, string[] mine, Func<(bool, string?)> write) in new (string, string[], Func<(bool, string?)>)[]
            {
                ("a text", new[] { text }, () => ComposeDocument.WriteDraftText(document, text, DraftTextLayout.Paragraphs, replaceToEndWhenNoBoundary: true)),
                ("a signature", new[] { text, DraftsOnTheWire.SignatureWord }, () => ComposeDocument.ApplySignature(document, own)),
                ("a second text", new[] { text, DraftsOnTheWire.SignatureWord }, () => ComposeDocument.WriteDraftText(document, text, DraftTextLayout.Paragraphs, replaceToEndWhenNoBoundary: true)),
            })
            {
                (bool done, string? error) = write();
                bool signedByOutlook = step == "a text" && what.Contains("default", StringComparison.Ordinal);
                string whole = ComposeDocument.ReadWholeText(document);
                string? wrong = done ? DraftsOnTheWire.NotOnceInOrder(whole, mine.Concat(_senders).ToArray()) : error;
                string row = "PANE " + what + ", " + step + ": " + (wrong ?? "all of the quoted mail is there")
                    + (signedByOutlook ? "; Outlook's own signature is " + (whole.Contains(DraftsOnTheWire.SignatureWord, StringComparison.Ordinal) ? "there" : "not there") : string.Empty);
                Say(row);
                if (wrong != null)
                {
                    _wrong.Add(row);
                }
            }

            return (object?)null;
        });
    }

    /// <summary>A reply or forward a person started in Outlook's window, typed in and maybe put a picture in, saved as a draft.</summary>
    private string StartedByHand(string source, string typed, bool forward = false, string? picture = null)
    {
        LiveStoreWriteGuard.Assert(Run.Hub, StoreWriteKind.Draft, "wire reply by hand");
        string entryId = (string)InAFreshWindow(source, forward, document =>
        {
            dynamic windows = ((dynamic)document).Windows;
            dynamic window = windows.Item(1);
            dynamic selection = window.Selection;
            selection.TypeText(typed);
            if (picture != null)
            {
                dynamic shapes = selection.InlineShapes;
                Q149Com.Release((object)shapes.AddPicture(picture, false, true));
                Q149Com.Release((object)shapes);
            }

            Q149Com.Release((object)selection);
            Q149Com.Release((object)window);
            Q149Com.Release((object)windows);
            return "save";
        })!;
        Run.Allow(entryId);
        return entryId;
    }

    /// <summary>
    /// A reply or forward made and shown as Outlook's own buttons do it, <paramref name="work"/> on its document, and its window
    /// closed again: thrown away, or saved when the work gives "save"; then the answer is the draft's id.
    /// </summary>
    private object? InAFreshWindow(string source, bool forward, Func<object, object?> work)
    {
        Q149Drafts.Refuse(Q149ProbeGuards.RefuseEntryId(source, Run.Created));
        return _client!.Run((_, ns) =>
        {
            dynamic? item = null;
            dynamic? derived = null;
            dynamic? inspector = null;
            object? document = null;
            bool closed = false;
            try
            {
                item = ns.GetItemFromID(source, _storeId);
                derived = forward ? item.Forward() : item.Reply();
                Q149Drafts.Refuse(Q149ProbeGuards.RefuseSubject((string?)derived.Subject, Run.Marker));
                Q149Drafts.SetSendUsingHub(ns, derived, Run.HubAddress);
                derived.Display(false);
                inspector = derived.GetInspector;
                Q149EditorRead read = Q149Editor.ReadEditor((object)inspector, 10_000, 250);
                document = read.Document ?? throw new InvalidOperationException("wire: no editor in the window (" + Q149Editor.DescribeRead(read) + ")");
                PumpedStaRunner.PumpedWait(1000);
                object? made = work(document);
                if (made is "save")
                {
                    if (forward)
                    {
                        dynamic recipients = derived.Recipients;
                        Q149Com.Release((object)recipients.Add(Run.HubAddress));
                        _ = recipients.ResolveAll();
                        Q149Com.Release((object)recipients);
                    }

                    derived.Save();
                    made = (string)derived.EntryID;
                }

                inspector.Close(LiveComposeProbe.OlDiscard);
                closed = true;
                return made;
            }
            finally
            {
                if (!closed && inspector != null)
                {
                    try
                    {
                        inspector!.Close(LiveComposeProbe.OlDiscard);
                    }
                    catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                    {
                    }
                }

                Q149Com.Release(document);
                Q149Com.Release((object?)inspector);
                Q149Com.Release((object?)derived);
                Q149Com.Release((object?)item);
            }
        });
    }

    /// <summary>
    /// The hub account's default signature for replies and forwards is the run's own while <paramref name="work"/> runs, set by
    /// the product's manage_signature and put back afterwards exactly as it was.
    /// </summary>
    private void WithADefaultSignature(Action work)
    {
        string profile = _client!.Run((_, ns) => (string)ns.CurrentProfileName);
        SignatureDefaultsRow row = new ProfileSignatureDefaultsStore().ReadAccounts().FirstOrDefault(r =>
            ProfileAccountEntries.ProfileEquals(r.Profile, profile) && ProfileAccountEntries.AddressEquals(r.Account, Run.HubAddress))
            ?? throw new InvalidOperationException("wire: the running profile's account list has no hub");
        RawRegistryValues before = LivePhase4Fixture.CaptureDefaults(row);
        try
        {
            Service.ManageSignature(new ManageSignatureRequest
            {
                Action = "set_default",
                Name = _wire!.Signature.Name,
                DefaultForProfile = profile,
                DefaultForAccount = row.Account,
                DefaultForScope = "reply",
            });
            work();
        }
        finally
        {
            before.Restore();
        }

        LivePhase4Fixture.AssertDefaultsAre(row);
    }

    /// <summary>The sent copy of <paramref name="draft"/>: the same item moved, or a new one in Sent Items; null after a minute.</summary>
    private string? SentCopy(string draft, string subject)
    {
        LiveWaitBudget wait = LiveWaitBudget.OfSeconds(60);
        while (wait.HasTimeLeft)
        {
            string? found = _client!.Run((_, ns) =>
            {
                dynamic? item = null;
                try
                {
                    item = ns.GetItemFromID(draft, _storeId);
                    return (bool)item.Sent ? draft : null;
                }
                catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                {
                    return null;
                }
                finally
                {
                    Q149Com.Release((object?)item);
                }
            }) ?? Newest(SentItems, "[SentOn]", subject);
            if (found != null)
            {
                Run.Allow(found);
                return found;
            }

            Thread.Sleep(700);
        }

        return null;
    }

    private void MarkTheLastLineAsASignature(string entryId)
    {
        LiveStoreWriteGuard.Assert(Run.Hub, StoreWriteKind.Draft, "wire signature mark");
        WithDocument(entryId, save: true, document =>
        {
            dynamic doc = document;
            dynamic paragraphs = doc.Paragraphs;
            dynamic last = paragraphs.Item((int)paragraphs.Count);
            dynamic range = last.Range;
            dynamic names = doc.Bookmarks;
            object mark = names.Add(ComposeDocument.SignatureBookmark, range);
            foreach (object held in new object[] { mark, names, range, last, paragraphs })
            {
                Q149Com.Release(held);
            }

            return string.Empty;
        });
    }

    /// <summary>What Word has of a draft when it is opened: its format, its hidden bookmarks, and its first paragraphs.</summary>
    private void Show(string what, string entryId)
    {
        string format = Facts(entryId, export: null)["bodyFormat"];
        Say("DOC " + what + " | format " + format + " | " + WithDocument(entryId, save: false, Describe));
    }

    /// <summary>A document's hidden bookmarks with their places, and its first paragraphs.</summary>
    private static string Describe(object document)
    {
        dynamic doc = document;
        List<string> seen = new();
        dynamic names = doc.Bookmarks;
        names.ShowHidden = true;
        for (int i = 1; i <= (int)names.Count; i++)
        {
            dynamic name = names.Item(i);
            dynamic at = name.Range;
            seen.Add("bookmark " + (string)name.Name + " " + (int)at.Start + "-" + (int)at.End);
            Q149Com.Release((object)at);
            Q149Com.Release((object)name);
        }

        dynamic paragraphs = doc.Paragraphs;
        for (int i = 1; i <= Math.Min(20, (int)paragraphs.Count); i++)
        {
            dynamic paragraph = paragraphs.Item(i);
            dynamic range = paragraph.Range;
            string text = ((string?)range.Text ?? string.Empty).Replace("\r", "<p>", StringComparison.Ordinal).Replace("\v", "<br>", StringComparison.Ordinal);
            seen.Add((int)range.Start + ": " + string.Concat(text.Select(c => char.IsControl(c) ? "<" + (int)c + ">" : c.ToString())) + TopBorder((object)paragraph));
            Q149Com.Release((object)range);
            Q149Com.Release((object)paragraph);
        }

        Q149Com.Release((object)paragraphs);
        Q149Com.Release((object)names);
        return string.Join(" | ", seen);
    }

    private static string TopBorder(object paragraph)
    {
        object? borders = null;
        object? top = null;
        try
        {
            borders = ((dynamic)paragraph).Borders;
            top = ((dynamic)borders!).Item(-1); // wdBorderTop
            return (int)((dynamic)top!).LineStyle == 0 ? string.Empty : " (a line above it)";
        }
        catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
        {
            return " (border not read)";
        }
        finally
        {
            Q149Com.Release(top);
            Q149Com.Release(borders);
        }
    }

    /// <summary>A draft of this run in a window that is not shown, as the product opens one, closed again saved or not.</summary>
    private string WithDocument(string entryId, bool save, Func<object, string> work)
    {
        Q149Drafts.Refuse(Q149ProbeGuards.RefuseEntryId(entryId, Run.Created));
        return _client!.Run((_, ns) =>
        {
            dynamic? item = null;
            dynamic? inspector = null;
            object? document = null;
            try
            {
                item = ns.GetItemFromID(entryId, _storeId);
                Q149Drafts.RequireOwnUnsentDraft(Run, item);
                inspector = item.GetInspector;
                document = ComposeSurface.ReadEditorDirectly((object)inspector, out string? error)
                    ?? throw new InvalidOperationException("wire: no editor (" + error + ")");
                string seen = work(document);
                if (save)
                {
                    Assert.Null(DraftEdit.MarkChanged((object)inspector));
                }

                inspector.Close(save ? LiveComposeProbe.OlSave : LiveComposeProbe.OlDiscard);
                return seen;
            }
            finally
            {
                Q149Com.Release(document);
                Q149Com.Release((object?)inspector);
                Q149Com.Release((object?)item);
            }
        });
    }

    private static string Pack(byte[] bytes)
    {
        using MemoryStream packed = new();
        using (GZipStream zip = new(packed, CompressionLevel.SmallestSize, leaveOpen: true))
        {
            zip.Write(bytes);
        }

        return Convert.ToBase64String(packed.ToArray());
    }

    private void Say(string line)
    {
        _output.WriteLine(line);
        if (!line.StartsWith("WIRERAW", StringComparison.Ordinal) && !line.StartsWith("WIREMSG", StringComparison.Ordinal))
        {
            Console.WriteLine(line);
        }
    }
}
