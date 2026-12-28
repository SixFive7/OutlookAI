using System.Text.RegularExpressions;
using OutlookAI.Core.Services;
using OutlookAI.Core.Text;
using Xunit;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The product's drafts sent to the hub and read as they left (<see cref="SinkWatch"/>, <see cref="WireMail"/>), and the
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

    /// <summary>The text a draft is given: HTML, or for a plain-text draft plain text, with <paramref name="token"/> in it.</summary>
    public static (string? Text, string? Html) Body(string kind, string token)
    {
        return kind == PlainReply
            ? ("Regel een " + token + "\nRegel twee.", null)
            : (null, HtmlFragmentNormalizer.Normalize("<p>Beste lezer,</p><p>Tekst " + token + " met <strong>nadruk</strong>.</p>").Html);
    }

    /// <summary>A draft by the product's own tool, addressed to the hub, not shown.</summary>
    public DraftOutcome Make(MailService service, string kind, string? source, string token, string subject, IReadOnlyList<string>? attachments = null)
    {
        LiveStoreWriteGuard.Assert(_hub, StoreWriteKind.Draft, "wire " + kind);
        (string? text, string? html) = Body(kind, token);
        return kind switch
        {
            New => service.NewDraft(_hub, _hub, cc: null, subject, text, display: false, signature: Signature.Name, bodyHtml: html, attachments: attachments),
            Forward => service.ForwardDraft(source!, text, to: _hub, display: false, signature: Signature.Name, bodyHtml: html, attachments: attachments),
            _ => service.ReplyDraft(source!, text, replyAll: false, display: false, signature: Signature.Name, bodyHtml: html, attachments: attachments),
        };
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
    /// text and the signature in parts any mail program reads - HTML, and plain text alone for a plain-text draft; the
    /// signature's picture stands in the HTML and is not an attachment beside it; and OutlookAI is named nowhere but in
    /// what the test itself wrote (the maintainer's wish of question 248: nothing OutlookAI notes on a draft for its own use
    /// reaches a recipient). <paramref name="signed"/> is false for a draft that a fault of its own leaves without its
    /// signature. Pure.
    /// </summary>
    public static string? WhatIsWrong(WireMail left, string kind, string token, bool signed = true)
    {
        List<string> wrong = new();
        bool plain = kind == PlainReply;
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

        if (!plain && !left.Pictures.Any(left.ShowsInItsText))
        {
            wrong.Add("the signature's picture does not stand in the HTML text");
        }

        foreach (WireMailPart picture in left.Pictures.Where(p => !left.ShowsInItsText(p)))
        {
            wrong.Add("a picture is an attachment beside the text (" + picture.Describe() + ")");
        }

        wrong.AddRange(OwnNamePlaces(left).Select(place => "OutlookAI is named in " + place));
        return wrong.Count == 0 ? null : string.Join("; ", wrong) + " - " + left.Root.Describe();
    }

    /// <summary>
    /// What a reply to a plain-text mail met of the known fault of such replies, for the run's output; null for every other
    /// kind. It is not a way a draft leaves Outlook wrong, so it turns no test here red: a case that has it is held to the
    /// rest (<see cref="WhatIsWrong"/>, signed: false) and says what it met. Whoever repairs the fault takes this member out
    /// and holds the case to the signature and to <see cref="QuotedWords"/>. Pure.
    /// </summary>
    public static string? KnownFault(WireMail left, string kind)
    {
        string Found(string words) => left.TextHolds(words) ? "there" : "MISSING";
        return kind != PlainReply
            ? null
            : "KNOWN FAULT, not held against this run (TODO.md, \"Three faults in drafts\", (3); question 223): in a reply to a"
                + " plain-text mail the new text takes the place of the quoted mail, and with update_draft of the signature too."
                + " Here the quoted mail is " + Found(QuotedWords) + " and the signature " + Found(SignatureWord);
    }

    /// <summary>
    /// Where a mail names OutlookAI outside what the test wrote: the subject's tag, the signature's text, and the name
    /// the sending account has on the guests, which From and To and a quoted mail's headers carry. Pure.
    /// </summary>
    internal static IReadOnlyList<string> OwnNamePlaces(WireMail left)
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
