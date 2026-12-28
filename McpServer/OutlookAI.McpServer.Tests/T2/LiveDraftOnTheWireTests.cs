using System.Diagnostics;
using System.Globalization;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Text;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using OutlookAI.Core.Text;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// What a draft looks like when it leaves Outlook, read from the mail server that took it (<see cref="SinkWatch"/>) and
/// not from what Outlook makes of it on arrival. The question: the product adds Outlook's "Message" page to a draft's
/// inspector so that an edit is kept without a window (Q208 B), and the copies of such mails arrive with marks only
/// Outlook's own TNEF part carries - so do they leave with a winmail.dat, which every other mail program shows as an
/// attachment it cannot open?
/// <para>
/// Every mail is one row: a kind (a new mail, a reply, a forward, a reply to a plain-text mail), who made it (the product,
/// with the page; the same steps with the product's older promotion and no page; a person's own typing in Outlook's
/// window), what was done to the draft before it left, and how it was sent (the product's send, or the Send button of
/// Outlook's window). The rows, the raw mails and a saved copy of the drafts go to the test's output.
/// </para>
/// Nothing is sent to anyone but the hub itself (Q110), and every item carries the tag and the run's marker.
/// </summary>
[Collection(LiveCollections.ComposeSurface)]
[Trait("Category", "Live")]
public sealed class LiveDraftOnTheWireTests
{
    private const string Common = "http://schemas.microsoft.com/mapi/id/{00062008-0000-0000-C000-000000000046}/";
    private const string Tag = "http://schemas.microsoft.com/mapi/proptag/0x";
    private const string UseTnef = Common + "8582000B";
    private const string SignatureWord = "testhandtekening";

    private static readonly string[] Kinds = { "new", "reply", "forward", "plainreply" };

    /// <summary>What is tried on a draft the product made with the page, the ones that keep the page first.</summary>
    private static readonly string[] Remedies = { "useTnefFalse", "sendFormat", "richInfoFalse", "tracesRemoved", "bodyAssigned", "allTogether" };

    /// <summary>What is tried while the draft is written: each a way to commit the edit, by the harness's own steps.</summary>
    private static readonly string[] Commits =
    {
        "page", "pageRemovedBeforeClose", "pageUseTnefBeforeClose", "pageAddedAndRemovedFirst", "noPageItemTouched", "noPageDocumentUnsaved", "noPageSaveThenClose",
    };

    private readonly LiveQ149Fixture _fixture;
    private readonly ITestOutputHelper _output;
    private readonly List<string> _rows = new();
    private readonly Dictionary<string, SortedDictionary<string, string>> _withoutThePage = new(StringComparer.Ordinal);
    private Q149OutlookClient? _client;
    private SinkWatch? _sink;
    private TestSignature? _signature;
    private string _storeId = string.Empty;
    private string _htmlSource = string.Empty;
    private string _plainSource = string.Empty;
    private string _scratch = string.Empty;
    private int _mails;
    private int _captured;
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
    public void WhatEachDraftLooksLikeWhenItLeaves()
    {
        if (!_fixture.Begin(_output))
        {
            return;
        }

        LiveComposeProbe.EnsureWindowedOutlook(Run.Settings, Run.Log);
        _scratch = Path.Combine(Path.GetTempPath(), "oai-wire-" + Run.Marker);
        Directory.CreateDirectory(_scratch);
        using TestSignature signature = TestSignature.Create(Run.Marker);
        using SinkWatch sink = new(Run.HubAddress);
        _signature = signature;
        _sink = sink;
        try
        {
            _client = Q149OutlookClient.Connect(new Stopwatch(), allowStart: false);
            _storeId = Q149Drafts.HubStoreId(Run, _client);
            _htmlSource = Source(plain: false);
            _plainSource = Source(plain: true);
            for (int round = 1; round <= 2; round++)
            {
                Round(round);
            }
        }
        finally
        {
            _client?.Dispose();
            _client = null;
            Say("WIRE sink: " + sink.Missed + " mail(s) listed and gone before they were read; last failure: " + (sink.LastFailure ?? "none"));
            foreach (string row in _rows)
            {
                Say(row);
            }

            Directory.Delete(_scratch, recursive: true);
        }

        Assert.True(_captured >= 24, "only " + _captured + " of " + _mails + " mails were read as they left");
    }

    private void Round(int round)
    {
        // Without the page first: its drafts are what "the page's traces" are told from.
        foreach (string kind in Kinds)
        {
            Mail(round, kind, "promoted", "none", window: false);
        }

        foreach (string kind in Kinds)
        {
            Mail(round, kind, "product", "none", window: false);
        }

        foreach (string kind in Kinds)
        {
            Mail(round, kind, "hand", "none", window: true);
        }

        foreach (string kind in Kinds)
        {
            Mail(round, kind, "product", "none", window: true);
        }

        // Once each; the second round repeats what a person would get.
        foreach (string commit in round == 1 ? Commits : Array.Empty<string>())
        {
            foreach (string kind in new[] { "new", "reply" })
            {
                Mail(round, kind, commit, "none", window: false);
            }
        }

        foreach (string remedy in round == 1 ? Remedies : Array.Empty<string>())
        {
            foreach (string kind in Kinds)
            {
                Mail(round, kind, "product", remedy, window: false);
            }
        }

        foreach (string remedy in Remedies)
        {
            foreach (string kind in new[] { "new", "reply" })
            {
                Mail(round, kind, "product", remedy, window: true);
            }
        }

        foreach (string kind in new[] { "new", "reply" })
        {
            Mail(round, kind, "promoted", "none", window: true);
        }
    }

    // ------------------------------------------------------------------ one mail

    private void Mail(int round, string kind, string maker, string remedy, bool window)
    {
        if (_failures >= 8)
        {
            return;
        }

        _mails++;
        int n = _mails;
        string cell = kind + " | " + maker + " | " + remedy + " | " + (window ? "window" : "tool");
        Q149Attempt attempt = new("WIRE", n);
        attempt.Set("round", round).Set("kind", kind).Set("maker", maker).Set("remedy", remedy).Set("sender", window ? "window" : "tool");
        string token = "WIRE" + n.ToString("000", CultureInfo.InvariantCulture) + Run.Marker;
        try
        {
            string entryId = Make(attempt, kind, maker, token, "wire-" + n.ToString("000", CultureInfo.InvariantCulture));
            SortedDictionary<string, string> made = Facts(entryId, export: round == 1 && kind is "new" or "reply" && remedy == "none" && !window ? "draft-" + n + "-" + maker + "-" + kind : null);
            attempt.Set("draft", made);
            if (maker == "promoted" && !window)
            {
                _withoutThePage[kind] = made;
            }

            if (maker != "hand" && !Holds(entryId, token))
            {
                attempt.Set("result", "the edit was not kept");
                _rows.Add("ROW " + round + " | " + cell + " | the edit was not kept");
                return;
            }

            if (remedy != "none")
            {
                attempt.Set("remedyResult", Remedy(remedy, kind, entryId, made));
                attempt.Set("draftAfterRemedy", Difference(made, Facts(entryId, export: round == 1 && kind == "new" && !window ? "remedied-" + n + "-" + remedy : null)));
            }

            (string subject, WireMail? left, int bytes) = Leave(attempt, entryId, window, byHand: maker == "hand", kind, token, n);
            string what = left == null ? "not read" : Describe(attempt, left, bytes, token, kind);
            string? arrived = Arrival(subject);
            if (arrived == null)
            {
                attempt.Set("arrived", false);
            }
            else
            {
                SortedDictionary<string, string> received = Facts(arrived, export: null);
                attempt.Set("received", received);
                what += " | received: " + string.Join(" ", received.Where(f => f.Key.StartsWith("attachment", StringComparison.Ordinal)).Select(f => f.Value));
            }

            string? sent = SentCopy(subject);
            if (sent != null)
            {
                attempt.Set("sentCopy", Difference(made, Facts(sent, export: round == 1 && kind == "new" && remedy == "none" ? "sent-" + n + "-" + maker : null)));
            }

            _rows.Add("ROW " + round + " | " + cell + " | " + what);
            _failures = 0;
        }
        catch (Exception ex) when (ex is not OutOfMemoryException)
        {
            _failures++;
            attempt.Set("failure", ex.GetType().Name + ": " + ex.Message);
            _rows.Add("ROW " + round + " | " + cell + " | FAILED " + ex.GetType().Name + ": " + ex.Message);
            Recover(ex);
        }
        finally
        {
            _sink!.Rest();
            Run.Write(attempt);
        }
    }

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

    private string Make(Q149Attempt attempt, string kind, string maker, string token, string label)
    {
        bool plain = kind == "plainreply";
        string? text = plain ? "Regel een " + token + "\nRegel twee." : null;
        string? html = plain ? null : HtmlFragmentNormalizer.Normalize("<p>Beste lezer,</p><p>Tekst " + token + " met <strong>nadruk</strong>.</p>").Html;
        string source = plain ? _plainSource : _htmlSource;
        if (maker == "product")
        {
            LiveStoreWriteGuard.Assert(Run.Hub, StoreWriteKind.Draft, "wire product draft");
            DraftOutcome draft = kind switch
            {
                "new" => Service.NewDraft(Run.Hub, Run.Hub, cc: null, Run.TaggedSubject(label), text, display: false, signature: _signature!.Name, bodyHtml: html),
                "forward" => Service.ForwardDraft(source, text, to: Run.Hub, display: false, signature: _signature!.Name, bodyHtml: html),
                _ => Service.ReplyDraft(source, text, replyAll: false, display: false, signature: _signature!.Name, bodyHtml: html),
            };
            Run.Allow(draft.EntryId);
            attempt.Set("placement", draft.BodyPlacement).Set("signatureApplied", draft.SignatureApplied).Set("composeError", draft.ComposeSurfaceError);
            return draft.EntryId;
        }

        string entryId = kind == "new"
            ? Q149Drafts.CreateTaggedDraft(Run, _client!, label, htmlBody: null, addressToHub: true).EntryId
            : Q149Drafts.CreateDerivedWithoutInspector(Run, _client!, source, _storeId, kind == "forward", label).EntryId;
        if (maker != "hand")
        {
            WriteThroughWord(attempt, entryId, maker, text, html);
        }

        return entryId;
    }

    /// <summary>
    /// The product's own steps on a saved draft - signature, text, pictures embedded - with the one thing under test
    /// changed: how the editor is had and how the edit is committed.
    /// <para>
    /// PROMOTED ON PURPOSE for the maker "promoted": it is what OutlookAI 3.1.0.325 did with every draft, before the
    /// page, and so the comparison this test is for.
    /// </para>
    /// </summary>
    private void WriteThroughWord(Q149Attempt attempt, string entryId, string maker, string? text, string? html)
    {
        Q149Drafts.Refuse(Q149ProbeGuards.RefuseEntryId(entryId, Run.Created));
        LiveStoreWriteGuard.Assert(Run.Hub, StoreWriteKind.Draft, "wire draft through Word");
        string outcome = _client!.Run((_, ns) =>
        {
            dynamic? item = null;
            dynamic? inspector = null;
            object? document = null;
            dynamic? current = null;
            bool closed = false;
            List<string> steps = new();
            try
            {
                item = ns.GetItemFromID(entryId, _storeId);
                Q149Drafts.RequireOwnUnsentDraft(Run, item);
                inspector = item.GetInspector;
                string? error;
                if (maker == "promoted")
                {
                    document = ComposeSurface.PromoteForWordEditor((object)inspector, out error);
                }
                else if (maker.StartsWith("page", StringComparison.Ordinal))
                {
                    if (maker == "pageAddedAndRemovedFirst")
                    {
                        steps.Add("page added: " + Page(inspector, add: true));
                        steps.Add("page removed: " + Page(inspector, add: false));
                        Q149EditorRead read = Q149Editor.ReadEditor((object)inspector, 2_000, 250);
                        document = read.Document;
                        error = read.Ok ? null : Q149Editor.DescribeRead(read);
                    }
                    else
                    {
                        document = ComposeSurface.ReadEditorDirectly((object)inspector, out error);
                    }
                }
                else
                {
                    Q149EditorRead read = Q149Editor.ReadEditor((object)inspector, 2_000, 250);
                    document = read.Document;
                    error = read.Ok ? null : Q149Editor.DescribeRead(read);
                }

                if (document == null)
                {
                    throw new InvalidOperationException("wire: no editor (" + error + ")");
                }

                (bool applied, string? signatureError) = ComposeDocument.ApplySignature(document, _signature!.FilePath);
                steps.Add("signature " + (applied ? "in" : signatureError));
                (bool written, string? writeError) = html != null
                    ? ComposeDocument.WriteDraftHtml(document, html, replaceToEndWhenNoBoundary: true)
                    : ComposeDocument.WriteDraftText(document, text!, DraftTextLayout.LineBreaks, replaceToEndWhenNoBoundary: true);
                steps.Add("text " + (written ? "in" : writeError));
                steps.Add("pictures embedded " + ComposeDocument.EmbedLinkedPictures(document));
                current = inspector.CurrentItem;
                switch (maker)
                {
                    case "promoted":
                        current.Save();
                        inspector.Close(LiveComposeProbe.OlDiscard);
                        break;
                    case "pageRemovedBeforeClose":
                        steps.Add("page removed: " + Page(inspector, add: false));
                        inspector.Close(LiveComposeProbe.OlSave);
                        break;
                    case "pageUseTnefBeforeClose":
                        steps.Add(SetProperty((object)current, UseTnef, false));
                        inspector.Close(LiveComposeProbe.OlSave);
                        break;
                    case "noPageItemTouched":
                        int importance = (int)current.Importance;
                        current.Importance = importance == 1 ? 2 : 1;
                        current.Importance = importance;
                        inspector.Close(LiveComposeProbe.OlSave);
                        break;
                    case "noPageDocumentUnsaved":
                        ((dynamic)document).Saved = false;
                        inspector.Close(LiveComposeProbe.OlSave);
                        break;
                    case "noPageSaveThenClose":
                        ((dynamic)document).Saved = false;
                        current.Save();
                        inspector.Close(LiveComposeProbe.OlSave);
                        break;
                    default:
                        inspector.Close(LiveComposeProbe.OlSave);
                        break;
                }

                closed = true;
                return string.Join("; ", steps);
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

                Q149Com.Release((object?)current);
                Q149Com.Release(document);
                Q149Com.Release((object?)inspector);
                Q149Com.Release((object?)item);
            }
        });
        attempt.Set("written", outcome);
    }

    private static string Page(dynamic inspector, bool add)
    {
        dynamic? pages = null;
        try
        {
            pages = inspector.ModifiedFormPages;
            if (add)
            {
                object page = pages.Add("Message");
                Q149Com.Release(page);
            }
            else
            {
                pages.Remove("Message");
            }

            return "yes, " + (int)pages.Count + " left";
        }
        catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
        {
            return OutlookComSession.DescribeComFailure(ex);
        }
        finally
        {
            Q149Com.Release((object?)pages);
        }
    }

    // ------------------------------------------------------------------ what is tried on a saved draft

    private string Remedy(string remedy, string kind, string entryId, SortedDictionary<string, string> made)
    {
        Q149Drafts.Refuse(Q149ProbeGuards.RefuseEntryId(entryId, Run.Created));
        LiveStoreWriteGuard.Assert(Run.Hub, StoreWriteKind.Draft, "wire remedy");
        bool all = remedy == "allTogether";
        bool plain = kind == "plainreply";
        return _client!.Run((_, ns) =>
        {
            dynamic? item = null;
            List<string> steps = new();
            try
            {
                item = ns.GetItemFromID(entryId, _storeId);
                Q149Drafts.RequireOwnUnsentDraft(Run, item);
                object target = item;
                if (remedy == "tracesRemoved" || all)
                {
                    steps.AddRange(RemoveTraces(target, made, _withoutThePage.TryGetValue(kind, out SortedDictionary<string, string>? plainFacts) ? plainFacts : null));
                }

                if (remedy == "useTnefFalse" || all)
                {
                    steps.Add(SetProperty(target, UseTnef, false));
                }

                if (remedy == "sendFormat" || all)
                {
                    steps.Add(SetProperty(target, Tag + "59090003", plain ? 1 : 2));
                    steps.Add(SetProperty(target, Tag + "59020003", plain ? 0x00060000 : 0x00160000));
                }

                if (remedy == "richInfoFalse" || all)
                {
                    dynamic recipients = item.Recipients;
                    try
                    {
                        for (int i = 1; i <= (int)recipients.Count; i++)
                        {
                            object recipient = recipients[i];
                            try
                            {
                                steps.Add(SetProperty(recipient, Tag + "3A40000B", false));
                            }
                            finally
                            {
                                Q149Com.Release(recipient);
                            }
                        }
                    }
                    finally
                    {
                        Q149Com.Release((object)recipients);
                    }
                }

                if (remedy == "bodyAssigned")
                {
                    if (plain)
                    {
                        item.Body = (string)item.Body;
                    }
                    else
                    {
                        item.HTMLBody = (string)item.HTMLBody;
                    }

                    steps.Add("body assigned to itself");
                }

                item.Save();
                return string.Join("; ", steps);
            }
            finally
            {
                Q149Com.Release((object?)item);
            }
        });
    }

    /// <summary>Puts every named property the page's draft has, and the one without it lacks or holds otherwise, back as that one has it.</summary>
    private static List<string> RemoveTraces(object item, SortedDictionary<string, string> made, SortedDictionary<string, string>? without)
    {
        List<string> steps = new();
        if (without == null)
        {
            steps.Add("no draft without the page to compare with");
            return steps;
        }

        foreach ((string key, string value) in made.Where(f => f.Key.StartsWith("0x85", StringComparison.Ordinal)))
        {
            bool there = without.TryGetValue(key, out string? other);
            if (there && other == value)
            {
                continue;
            }

            string name = Common + key[2..];
            if (!there)
            {
                steps.Add(DeleteProperty(item, name) + " (was " + value + ")");
            }
            else if (key.EndsWith("000B", StringComparison.Ordinal))
            {
                steps.Add(SetProperty(item, name, bool.Parse(other!)));
            }
            else if (key.EndsWith("0003", StringComparison.Ordinal))
            {
                steps.Add(SetProperty(item, name, int.Parse(other!, CultureInfo.InvariantCulture)));
            }
        }

        return steps;
    }

    private static string SetProperty(object owner, string name, object value)
    {
        dynamic accessor = ((dynamic)owner).PropertyAccessor;
        string what = name[(name.LastIndexOf('/') + 1)..] + "=" + Convert.ToString(value, CultureInfo.InvariantCulture);
        try
        {
            accessor.SetProperty(name, value);
            return what;
        }
        catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
        {
            return what + " refused: " + OutlookComSession.DescribeComFailure(ex);
        }
        finally
        {
            Q149Com.Release((object)accessor);
        }
    }

    private static string DeleteProperty(object owner, string name)
    {
        dynamic accessor = ((dynamic)owner).PropertyAccessor;
        string what = "delete " + name[(name.LastIndexOf('/') + 1)..];
        try
        {
            accessor.DeleteProperty(name);
            return what;
        }
        catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
        {
            return what + " refused: " + OutlookComSession.DescribeComFailure(ex);
        }
        finally
        {
            Q149Com.Release((object)accessor);
        }
    }

    // ------------------------------------------------------------------ sending and reading what left

    private (string Subject, WireMail? Left, int Bytes) Leave(Q149Attempt attempt, string entryId, bool window, bool byHand, string kind, string token, int n)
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
        LiveStoreWriteGuard.Assert(Run.Hub, StoreWriteKind.Send, "wire send to self");
        _sink!.Arm();
        if (window)
        {
            attempt.Set("sentBy", _client.Run((_, ns) => SendFromTheWindow((object)ns, entryId, byHand, kind, token)));
        }
        else
        {
            SendOutcome issued = Service.Send(entryId);
            Assert.False(string.IsNullOrEmpty(issued.ConfirmToken), "wire: the product gave no confirm code");
            attempt.Set("sentBy", "send tool, sent " + Service.Send(entryId, issued.ConfirmToken).Sent);
        }

        SinkMail? mail = _sink.Take(TimeSpan.FromSeconds(5));
        for (int i = 0; mail == null && i < 6; i++)
        {
            LiveOutlookTestMailer.RequestDelivery();
            mail = _sink.Take(TimeSpan.FromSeconds(10));
        }

        if (mail == null)
        {
            return (subject, null, 0);
        }

        _captured++;
        Say("WIRERAW " + n + " " + Pack(mail.Raw));
        return (subject, WireMail.Parse(mail.Raw), mail.Raw.Length);
    }

    /// <summary>
    /// As a person sends: the draft opened in Outlook's own window, something typed at the insertion point - the whole
    /// mail and a picture when nothing made it before - and the window's Send button pressed. Says how it went.
    /// </summary>
    private string SendFromTheWindow(object nameSpace, string entryId, bool byHand, string kind, string token)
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
            selection.TypeText(byHand ? "Tekst " + token + " getypt." : "Nog iets getypt. ");
            if (byHand)
            {
                selection.TypeParagraph();
                selection.TypeText("Groet, " + SignatureWord);
                selection.TypeParagraph();
                if (kind != "plainreply")
                {
                    dynamic shapes = ((dynamic)document).InlineShapes;
                    dynamic range = selection.Range;
                    try
                    {
                        string picture = Path.Combine(Path.GetDirectoryName(_signature!.FilePath)!, _signature.Name + "_files", "sigimg.png");
                        object shape = shapes.AddPicture(picture, false, true, range);
                        Q149Com.Release(shape);
                    }
                    finally
                    {
                        Q149Com.Release((object)range);
                        Q149Com.Release((object)shapes);
                    }
                }
            }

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

    private static string Describe(Q149Attempt attempt, WireMail left, int bytes, string token, string kind)
    {
        attempt.Set("wireBytes", bytes)
            .Set("wire", left.Root.Describe())
            .Set("wireTnef", left.HasTnef)
            .Set("wireHtml", left.HasHtml)
            .Set("wirePictures", left.Pictures.Count)
            .Set("wireText", left.TextHolds(token))
            .Set("wireSignature", left.TextHolds(SignatureWord))
            .Set("wireTnefHeader", left.Header("X-MS-TNEF-Correlator") != null);
        return (left.HasTnef ? "WINMAIL.DAT" : "normal") + " | " + left.Root.Describe()
            + " | text " + (left.TextHolds(token) ? "yes" : "NO") + ", signature " + (left.TextHolds(SignatureWord) ? "yes" : "NO") + (kind == "plainreply" ? " (plain)" : string.Empty);
    }

    // ------------------------------------------------------------------ reading items

    /// <summary>The next mail of this run in the hub's Inbox with <paramref name="subject"/> that no earlier row had; null after two minutes.</summary>
    private string? Arrival(string subject)
    {
        LiveWaitBudget wait = LiveWaitBudget.OfSeconds(120);
        for (int polls = 0; wait.HasTimeLeft; polls++)
        {
            if (polls % 8 == 0)
            {
                LiveOutlookTestMailer.RequestDelivery();
            }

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

    private string? SentCopy(string subject)
    {
        for (int i = 0; i < 6; i++)
        {
            string? found = Newest(5, "[SentOn]", subject);
            if (found != null)
            {
                Run.Allow(found);
                return found;
            }

            Thread.Sleep(500);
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
                foreach (string tag in new[] { "0E1F000B", "10160003", "59090003", "59020003", "0E070003", "3FDE0003", "0E1B000B", "10800003", "007F0102", "10090102" })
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
                ReadRichInfo((object)item, read);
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
                    read["attachment" + i] = "[" + (string)attachment.FileName + " " + (int)attachment.Size + " bytes; "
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

    private static void ReadRichInfo(object item, SortedDictionary<string, string> read)
    {
        dynamic recipients = ((dynamic)item).Recipients;
        try
        {
            for (int i = 1; i <= (int)recipients.Count; i++)
            {
                object recipient = recipients[i];
                try
                {
                    SortedDictionary<string, string> of = new(StringComparer.Ordinal);
                    ReadProperties(recipient, new List<(string, string)> { ("richInfo", Tag + "3A40000B"), ("encoding", Tag + "3A710003") }, of);
                    read["recipient" + i] = string.Join("; ", of.Select(f => f.Key + " " + f.Value));
                }
                finally
                {
                    Q149Com.Release(recipient);
                }
            }
        }
        finally
        {
            Q149Com.Release((object)recipients);
        }
    }

    // ------------------------------------------------------------------ shared

    /// <summary>A mail to reply to: written with no window, sent to the hub by the product's send, and received.</summary>
    private string Source(bool plain)
    {
        string token = (plain ? "WIREPLAINSOURCE" : "WIREHTMLSOURCE") + Run.Marker;
        string entryId = Q149Drafts.CreateTaggedDraft(
            Run, _client!, plain ? "wire-source-plain" : "wire-source-html",
            plain ? null : "<html><body><p>Origineel bericht " + token + "</p><p>Tweede regel.</p></body></html>", addressToHub: true).EntryId;
        if (plain)
        {
            _ = _client!.Run<object?>((_, ns) =>
            {
                dynamic? item = null;
                try
                {
                    item = ns.GetItemFromID(entryId, _storeId);
                    Q149Drafts.RequireOwnUnsentDraft(Run, item);
                    item.BodyFormat = 1;
                    item.Body = "Origineel bericht " + token + "\r\nTweede regel.";
                    item.Save();
                    return null;
                }
                finally
                {
                    Q149Com.Release((object?)item);
                }
            });
        }

        Q149Attempt attempt = new("WIRE-SOURCE", plain ? 2 : 1);
        (string subject, WireMail? left, _) = Leave(attempt, entryId, window: false, byHand: false, plain ? "plainreply" : "new", token, plain ? 902 : 901);
        _sink!.Rest();
        string arrived = Arrival(subject) ?? throw new TimeoutException("wire: the mail to reply to did not arrive");
        attempt.Set("wire", left?.Root.Describe()).Set("received", Facts(arrived, export: null));
        Run.Write(attempt);
        return arrived;
    }

    /// <summary>What <paramref name="after"/> holds otherwise than <paramref name="before"/>, as "before -> after".</summary>
    private static SortedDictionary<string, string> Difference(SortedDictionary<string, string> before, SortedDictionary<string, string> after)
    {
        SortedDictionary<string, string> changed = new(StringComparer.Ordinal);
        foreach (string key in before.Keys.Union(after.Keys, StringComparer.Ordinal))
        {
            string was = before.TryGetValue(key, out string? b) ? b : "absent";
            string now = after.TryGetValue(key, out string? a) ? a : "absent";
            if (was != now)
            {
                changed[key] = was + " -> " + now;
            }
        }

        return changed;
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
