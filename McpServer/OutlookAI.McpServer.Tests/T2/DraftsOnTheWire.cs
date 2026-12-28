using System.Text.RegularExpressions;
using OutlookAI.Core.Services;
using OutlookAI.Core.Text;
using Xunit;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The product's drafts sent to the hub and read as they left (<see cref="SinkWatch"/>, <see cref="MailOnTheWire"/>), and the
/// one rule they are held to. Shared by the regular live test (<see cref="LiveDraftsLeaveAsNormalMailTests"/>) and the
/// measurement that repeats it and tries what a person does with the draft afterwards
/// (<see cref="LiveDraftOnTheWireTests"/>).
/// </summary>
internal sealed class DraftsOnTheWire : IDisposable
{
    public const string New = "new";
    public const string Reply = "reply";
    public const string Forward = "forward";

    /// <summary>A reply to a plain-text mail: a plain-text draft.</summary>
    public const string PlainReply = "plainreply";

    /// <summary>
    /// The other ways to a draft that quotes a mail: "plain" or "rich" for the mail it is made from, then what is done with it.
    /// </summary>
    public const string ReplyAll = "replyall";
    public const string PlainReplyAll = "plainreplyall";
    public const string PlainForward = "plainforward";
    public const string RichReply = "richreply";
    public const string RichReplyAll = "richreplyall";
    public const string RichForward = "richforward";

    /// <summary>The distinctive word every test signature carries.</summary>
    public const string SignatureWord = "testhandtekening";

    /// <summary>The first words of the mail that every reply and forward here is made from.</summary>
    public const string QuotedWords = "Origineel bericht";

    /// <summary>The program's own name: what it would write on a draft for its own use would carry it.</summary>
    private const string OwnName = "OutlookAI";

    private readonly string _hub;
    private readonly SinkWatch _sink;

    /// <param name="hub">The hub's address, which on every test guest is its store's name.</param>
    /// <param name="marker">The run's marker, for the signature's name.</param>
    public DraftsOnTheWire(string hub, string marker)
    {
        _hub = hub;
        _sink = new SinkWatch(hub);
        Signature = TestSignature.Create(marker);
    }

    public static IReadOnlyList<string> Kinds { get; } = new[] { New, Reply, Forward, PlainReply };

    /// <summary>The signature every draft gets: two lines and a picture.</summary>
    public TestSignature Signature { get; }

    /// <summary>What the sink did not give, for the end of a run.</summary>
    public string SinkFacts => _sink.Missed + " mail(s) listed and gone before they were read; last failure: " + (_sink.LastFailure ?? "none");

    /// <summary>Whether a kind is made from a plain-text mail, and so is a plain-text draft.</summary>
    public static bool IsPlain(string kind) => kind.StartsWith("plain", StringComparison.Ordinal);

    /// <summary>Whether a kind is made from a rich-text mail, and so is a rich-text draft.</summary>
    public static bool IsRich(string kind) => kind.StartsWith("rich", StringComparison.Ordinal);

    /// <summary>The text a draft is given: HTML, or for a plain-text or rich-text draft plain text, with <paramref name="token"/> in it.</summary>
    public static (string? Text, string? Html) Body(string kind, string token)
    {
        return IsPlain(kind) || IsRich(kind)
            ? ("Regel een " + token + "\nRegel twee.", null)
            : (null, HtmlFragmentNormalizer.Normalize("<p>Beste lezer,</p><p>Tekst " + token + " met <strong>nadruk</strong>.</p>").Html);
    }

    /// <summary>
    /// A draft by the product's own tool, addressed to the hub, not shown. With <paramref name="byDefault"/> no signature is
    /// named, so that the account's default goes in, which the caller has set.
    /// </summary>
    public DraftOutcome Make(
        MailService service, string kind, string? source, string token, string subject, IReadOnlyList<string>? attachments = null,
        bool signed = true, bool byDefault = false)
    {
        LiveStoreWriteGuard.Assert(_hub, StoreWriteKind.Draft, "wire " + kind);
        (string? text, string? html) = Body(kind, token);
        string? signature = byDefault ? null : signed ? Signature.Name : "none";
        return kind == New
            ? service.NewDraft(_hub, _hub, cc: null, subject, text, display: false, signature: signature, bodyHtml: html, attachments: attachments)
            : kind.EndsWith(Forward, StringComparison.Ordinal)
                ? service.ForwardDraft(source!, text, to: _hub, display: false, signature: signature, bodyHtml: html, attachments: attachments)
                : service.ReplyDraft(source!, text, replyAll: kind.EndsWith("all", StringComparison.Ordinal), display: false, signature: signature, bodyHtml: html, attachments: attachments);
    }

    /// <summary>Sends the draft by the product's send, confirmed as an agent does, and gives the mail as it left; null when the sink never had it.</summary>
    public SinkMail? Send(MailService service, string entryId)
    {
        return Catch(() =>
        {
            SendOutcome issued = service.Send(entryId);
            Assert.False(string.IsNullOrEmpty(issued.ConfirmToken), "the product gave no confirm code");
            Assert.True(service.Send(entryId, issued.ConfirmToken).Sent, "the product did not send the draft");
        });
    }

    /// <summary>The mail that <paramref name="send"/> makes Outlook hand over, raw; null when none came within about a minute.</summary>
    public SinkMail? Catch(Action send)
    {
        LiveStoreWriteGuard.Assert(_hub, StoreWriteKind.Send, "wire send to self");
        _sink.Arm();
        try
        {
            send();
            SinkMail? mail = _sink.Take(TimeSpan.FromSeconds(5));
            for (int i = 0; mail == null && i < 6; i++)
            {
                LiveOutlookTestMailer.RequestDelivery();
                mail = _sink.Take(TimeSpan.FromSeconds(10));
            }

            return mail;
        }
        finally
        {
            _sink.Rest();
        }
    }

    /// <summary>
    /// What is wrong with a draft of the product as it left; null when nothing is. It carries no winmail.dat; it holds the
    /// text, the signature and the mail it quotes, in that order, in parts any mail program reads - HTML, and plain text
    /// alone for a plain-text draft; the signature's picture stands in the HTML and is not an attachment beside it, which a
    /// rich-text draft, where Outlook decides, is not held to; and OutlookAI is named nowhere but in
    /// what the test itself wrote (the maintainer's wish of question 248: nothing OutlookAI notes on a draft for its own use
    /// reaches a recipient). <paramref name="signed"/> is false for a draft made without a signature, or left without one by a
    /// fault of its own (<see cref="KnownFault"/>). Pure.
    /// </summary>
    public static string? WhatIsWrong(MailOnTheWire left, string kind, string token, bool signed = true)
    {
        List<string> wrong = new();
        bool plain = IsPlain(kind);
        bool pictures = !plain && !IsRich(kind);
        if (left.HasTnef)
        {
            wrong.Add("it carries a winmail.dat");
        }

        if (!plain && !left.HasHtml)
        {
            wrong.Add("it has no HTML text");
        }

        if (!left.TextHolds(token))
        {
            wrong.Add("the text is not in it");
        }

        if (signed && !left.TextHolds(SignatureWord))
        {
            wrong.Add("the signature is not in it");
        }

        if (kind != New && !left.TextHolds(QuotedWords))
        {
            wrong.Add("the quoted mail is not in it");
        }

        if (!InOrder(left, token, SignatureWord, QuotedWords))
        {
            wrong.Add("the text, the signature and the quoted mail do not stand in that order");
        }

        if (pictures && signed && !left.Pictures.Any(left.ShowsInItsText))
        {
            wrong.Add("the signature's picture does not stand in the HTML text");
        }

        foreach (WireMailPart picture in left.Pictures.Where(p => pictures && !left.ShowsInItsText(p)))
        {
            wrong.Add("a picture is an attachment beside the text (" + picture.Describe() + ")");
        }

        wrong.AddRange(OwnNamePlaces(left).Select(place => "OutlookAI is named in " + place));
        return wrong.Count == 0 ? null : string.Join("; ", wrong) + " - " + left.Root.Describe();
    }

    /// <summary>
    /// What is wrong when a text does not hold each of <paramref name="words"/> once and in this order; null when it does. Pure.
    /// </summary>
    public static string? NotOnceInOrder(string text, params string[] words)
    {
        string? wrong = null;
        int after = 0;
        foreach (string word in words)
        {
            int at = text.IndexOf(word, StringComparison.Ordinal);
            string? fault = at < 0 ? word + " is not in it"
                : text.IndexOf(word, at + 1, StringComparison.Ordinal) >= 0 ? word + " is in it twice"
                : at < after ? word + " stands too high" : null;
            wrong = fault == null ? wrong : wrong == null ? fault : wrong + ", " + fault;
            after = Math.Max(after, at);
        }

        return wrong;
    }

    /// <summary>The plain text a mail left with, which has the same order as its HTML.</summary>
    public static string PlainTextOf(MailOnTheWire left) =>
        left.Root.All().FirstOrDefault(p => p.ContentType == "text/plain" && p.Name == null)?.Text ?? string.Empty;

    /// <summary>Whether those of the words that stand in the mail's plain text stand there in the given order.</summary>
    private static bool InOrder(MailOnTheWire left, params string[] words)
    {
        string text = PlainTextOf(left);
        List<int> places = words.Select(w => text.IndexOf(w, StringComparison.Ordinal)).Where(at => at >= 0).ToList();
        return places.SequenceEqual(places.OrderBy(at => at));
    }

    /// <summary>
    /// What an updated reply to a plain-text mail met of its known fault, for the run's output. It is not a way a draft leaves
    /// Outlook wrong, so it turns no test here red: such a case is held to the rest (<see cref="WhatIsWrong"/>, signed: false)
    /// and says what it met. Whoever repairs the fault takes this member out and holds the case to the signature. Pure.
    /// </summary>
    public static string KnownFault(MailOnTheWire left)
    {
        return "KNOWN FAULT, not held against this run (TODO.md, \"Three faults in drafts\", (3); question 223): update_draft on a reply"
            + " to a plain-text mail writes over its signature, which is " + (left.TextHolds(SignatureWord) ? "there" : "MISSING") + " here";
    }

    /// <summary>
    /// Where a mail names OutlookAI outside what the test wrote: the subject's tag, the signature's text, and the name
    /// the sending account has on the guests, which From and To and a quoted mail's headers carry. Pure.
    /// </summary>
    internal static IReadOnlyList<string> OwnNamePlaces(MailOnTheWire left)
    {
        string sender = Regex.Match(left.Header("from") ?? string.Empty, "^\\s*\"?([^\"<]*?)\"?\\s*<", RegexOptions.CultureInvariant).Groups[1].Value;
        bool Names(string? text) => NamesOutlookAi(text, sender);
        List<string> places = new();
        foreach ((string name, string value) in left.Headers)
        {
            if (Names(name + ": " + value))
            {
                places.Add("the header " + name);
            }
        }

        foreach (WireMailPart part in left.Root.All().Where(p => p.Parts.Count == 0))
        {
            string wide = System.Text.Encoding.Unicode.GetString(part.Bytes);
            string wideFromTheSecondByte = part.Bytes.Length == 0 ? string.Empty : System.Text.Encoding.Unicode.GetString(part.Bytes, 1, part.Bytes.Length - 1);
            if (Names(part.Text) || Names(wide) || Names(wideFromTheSecondByte) || Names(part.Name) || Names(part.ContentId))
            {
                places.Add("the part " + part.Describe());
            }
        }

        return places;
    }

    private static bool NamesOutlookAi(string? text, string sender)
    {
        if (text == null || !text.Contains(OwnName, StringComparison.OrdinalIgnoreCase))
        {
            return false;
        }

        // Word marks a name it does not know, so a tag can stand in the middle of the test's own words.
        string read = Regex.Replace(text, "</?span(?![^>]*" + OwnName + ")[^>]*>", string.Empty, RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        read = Regex.Replace(read, "\\s+", " ", RegexOptions.CultureInvariant);
        read = sender.Length == 0 ? read : read.Replace(sender, string.Empty, StringComparison.OrdinalIgnoreCase);
        read = Regex.Replace(read, "OutlookAI-McpTest|OutlookAI MCP", string.Empty, RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        return read.Contains(OwnName, StringComparison.OrdinalIgnoreCase);
    }

    public void Dispose()
    {
        _sink.Dispose();
        Signature.Dispose();
    }
}
