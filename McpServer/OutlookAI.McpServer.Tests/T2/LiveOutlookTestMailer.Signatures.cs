// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Runtime.InteropServices;
using Microsoft.CSharp.RuntimeBinder;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The mailer's part for signatures: what Outlook and Word themselves put in a compose window and list in their menu.
/// </summary>
public static partial class LiveOutlookTestMailer
{
    /// <summary>
    /// The signatures that Outlook itself would use and lists, read from Word's <c>EmailOptions.EmailSignature</c>
    /// while a draft of this run is open in its editor. The signature settings tests compare it with what OutlookAI
    /// reads.
    /// <para>
    /// Read-only. The draft must carry the tag and this run's marker. It is opened by its EntryID, because an inspector
    /// on an object that Outlook has just made can crash Outlook (runbook 4.6), and closed without saving. A failure is
    /// in <see cref="OutlookSignatureEngineView.Error"/> and is not thrown.
    /// </para>
    /// </summary>
    public static OutlookSignatureEngineView ReadSignatureEngine(string storeDisplayName, string entryIdHex, string uniqueMarker)
    {
        RequireStrongMarker(uniqueMarker);

        LiveArtifactLedger.Record(storeDisplayName, entryIdHex, uniqueMarker, nameof(ReadSignatureEngine));

        return WithStore(storeDisplayName, "the signature-engine read", (ns, store) =>
        {
            dynamic? item = null;
            object? inspector = null;
            object? document = null;
            try
            {
                item = ns.GetItemFromID(entryIdHex, (string)store.StoreID);
                string? subject = (string?)item.Subject;
                RequireTagged(subject, uniqueMarker, "open the item");

                // Activated because what Outlook's signature engine reports is known only for a compose window that
                // was activated. Reading a product's draft this way is a step that the crash in mso40uiwin32client.dll
                // needs (runbook 4.15), so T1 DraftReadPromotionTests lists each place that does it.
                inspector = item.GetInspector;
                document = ComposeSurface.PromoteForWordEditor(inspector!, out string? promoteError);
                if (document == null)
                {
                    return new OutlookSignatureEngineView(null, null, Array.Empty<string>(), "no editor: " + (promoteError ?? "unknown"));
                }

                return ReadSignatureEngineOf(document);
            }
            catch (Exception ex) when (ex is COMException or RuntimeBinderException or InvalidCastException)
            {
                return new OutlookSignatureEngineView(null, null, Array.Empty<string>(), ex.GetType().Name + ": " + ex.Message);
            }
            finally
            {
                if (inspector != null)
                {
                    try
                    {
                        ((dynamic)inspector).Close(1); // olDiscard: nothing is saved
                    }
                    catch (COMException)
                    {
                    }
                }

                Release(document);
                Release(inspector);
                Release(item);
            }
        });
    }

    /// <summary>
    /// The signatures for a new mail and for a reply, and every signature, as Word's <c>EmailOptions.EmailSignature</c>
    /// gives them in an open compose document. Never throws: a failure is in the view's Error.
    /// </summary>
    private static OutlookSignatureEngineView ReadSignatureEngineOf(object document)
    {
        dynamic? word = null;
        dynamic? signature = null;
        dynamic? entries = null;
        try
        {
            word = ((dynamic)document).Application;
            signature = word.EmailOptions.EmailSignature;
            string? newMessage = ReadOrSayWhy(() => (string?)signature.NewMessageSignature);
            string? reply = ReadOrSayWhy(() => (string?)signature.ReplyMessageSignature);
            List<string> names = new();
            entries = signature.EmailSignatureEntries;
            int count = (int)entries.Count;
            for (int i = 1; i <= count; i++)
            {
                dynamic? entry = null;
                try
                {
                    entry = entries.Item(i);
                    names.Add((string)entry.Name);
                }
                finally
                {
                    Release(entry);
                }
            }

            return new OutlookSignatureEngineView(newMessage, reply, names, null);
        }
        catch (Exception ex) when (ex is COMException or RuntimeBinderException or InvalidCastException)
        {
            return new OutlookSignatureEngineView(null, null, Array.Empty<string>(), ex.GetType().Name + ": " + ex.Message);
        }
        finally
        {
            Release(entries);
            Release(signature);
            Release(word);
        }
    }

    /// <summary>
    /// Office's control id of the Signature button in the compose ribbon, where a person picks another signature for
    /// the open mail or opens the Signatures dialog.
    /// </summary>
    public const string SignatureMenuControl = "SignatureInsertMenu";

    /// <summary>
    /// How often the editor of a compose window is asked for, a second apart. The first compose window of an Outlook
    /// session answers NoWordEditor (0x80004005) while Word still loads; later ones answer at once.
    /// </summary>
    internal const int EditorAttempts = 10;

    /// <summary>
    /// What Outlook itself puts in a new mail, a reply or a forward. The item is made as Outlook's own commands make
    /// it: added to the store's Drafts with the account <paramref name="accountSmtpAddress"/> as sender, or
    /// <c>Reply()</c> or <c>Forward()</c> on a mail of this run. Its inspector is opened on that object, which is where
    /// Outlook puts in the default signature of its settings. Read are the <c>_MailAutoSig</c> region and the text,
    /// whether the Signature button (<see cref="SignatureMenuControl"/>) is enabled and visible, who sends the item and
    /// for whom, and Word's view of the signatures. Without <paramref name="accountSmtpAddress"/> a new mail keeps the
    /// account that Outlook gives it.
    /// <para>
    /// Nothing is saved: the item is never saved and its inspector is closed without saving. But an inspector that is
    /// opened on an object Outlook has just made, and closed again, crashes Outlook about once in forty times
    /// (<c>OLMAPI32.DLL+0x2E411</c>, runbook 4.6). The product never does it, and the live runner has crash dumps
    /// switched on for every run.
    /// </para>
    /// <para>
    /// A failure is in <see cref="OutlookOwnSignatureReading.Error"/> and is not thrown. A source mail without the tag
    /// and this run's marker throws.
    /// </para>
    /// </summary>
    public static OutlookOwnSignatureReading ReadOutlookOwnSignature(
        string storeDisplayName, string? accountSmtpAddress, OutlookComposeKind kind, string? sourceEntryIdHex, string uniqueMarker)
    {
        RequireStrongMarker(uniqueMarker);

        if (kind != OutlookComposeKind.New && string.IsNullOrWhiteSpace(sourceEntryIdHex))
        {
            throw new ArgumentException("A reply or a forward needs the mail of this run it answers.", nameof(sourceEntryIdHex));
        }

        return WithStore(storeDisplayName, "the signature reading", (ns, store) =>
        {
            dynamic? drafts = null;
            dynamic? items = null;
            dynamic? source = null;
            dynamic? item = null;
            dynamic? sendUsing = null;
            object? inspector = null;
            object? document = null;
            object? commandBars = null;
            try
            {
                string storeId = (string)store.StoreID;
                if (kind == OutlookComposeKind.New)
                {
                    drafts = store.GetDefaultFolder(16); // olFolderDrafts
                    items = drafts.Items;
                    item = items.Add(0); // olMailItem
                    if (accountSmtpAddress != null)
                    {
                        SetSendingAccount(ns, item, accountSmtpAddress);
                    }

                    item.Subject = TaggedSubject(uniqueMarker, "outlook-own-new");
                }
                else
                {
                    source = ns.GetItemFromID(sourceEntryIdHex, storeId);
                    string? sourceSubject = (string?)source.Subject;
                    RequireTagged(sourceSubject, uniqueMarker, "answer the mail");

                    item = kind == OutlookComposeKind.Reply ? source.Reply() : source.Forward();
                }

                string? sendingAccount = null;
                string? onBehalfOf = null;
                try
                {
                    sendUsing = item.SendUsingAccount;
                    sendingAccount = sendUsing != null ? (string?)sendUsing.SmtpAddress : null;
                    onBehalfOf = (string?)item.SentOnBehalfOfName;
                }
                catch (COMException)
                {
                }

                // Outlook puts in the default signature here: in the inspector of an object that it has just made, and
                // only there (runbook 4.6).
                // Activated because what Outlook puts in is known only for a compose window that was activated. T1
                // DraftReadPromotionTests lists each place that activates one.
                inspector = item.GetInspector;
                string? promoteError = null;
                int editorAttempts = 0;
                while (document == null && editorAttempts < EditorAttempts)
                {
                    if (editorAttempts > 0)
                    {
                        PumpedStaRunner.PumpedWait(1000);
                    }

                    editorAttempts++;
                    document = ComposeSurface.PromoteForWordEditor(inspector!, out promoteError);
                }

                if (document == null)
                {
                    return OutlookOwnSignatureReading.Failed(
                        kind, sendingAccount, "no editor after " + editorAttempts + " attempt(s): " + (promoteError ?? "unknown"));
                }

                (bool regionFound, string? regionText, string? documentText) = ReadSignatureRegion(document);
                commandBars = ((dynamic)inspector!).CommandBars;
                (bool? enabled, string? enabledError) = TryMso(() => (bool)((dynamic)commandBars!).GetEnabledMso(SignatureMenuControl));
                (bool? visible, string? visibleError) = TryMso(() => (bool)((dynamic)commandBars!).GetVisibleMso(SignatureMenuControl));
                OutlookSignatureEngineView engine = ReadSignatureEngineOf(document);
                return new OutlookOwnSignatureReading(
                    kind, sendingAccount, regionFound, regionText, documentText, enabled, visible, enabledError ?? visibleError,
                    engine, null, editorAttempts, onBehalfOf);
            }
            catch (Exception ex) when (ex is COMException or RuntimeBinderException or InvalidCastException)
            {
                return OutlookOwnSignatureReading.Failed(kind, null, ex.GetType().Name + ": " + ex.Message);
            }
            finally
            {
                Release(commandBars);
                if (inspector != null)
                {
                    try
                    {
                        ((dynamic)inspector).Close(1); // olDiscard: nothing is saved
                    }
                    catch (COMException)
                    {
                    }
                }

                Release(document);
                Release(inspector);
                Release(sendUsing);
                Release(item);
                Release(source);
                Release(items);
                Release(drafts);
            }
        });
    }

    /// <summary>What stands in a compose document's <c>_MailAutoSig</c> region, where Outlook puts a signature, and in the document. Read-only.</summary>
    private static (bool Found, string? RegionText, string? DocumentText) ReadSignatureRegion(object document)
    {
        object? bookmarks = null;
        object? region = null;
        object? regionRange = null;
        object? content = null;
        try
        {
            bookmarks = ((dynamic)document).Bookmarks;
            ((dynamic)bookmarks!).ShowHidden = true; // _MailAutoSig is a hidden bookmark
            bool found = (bool)((dynamic)bookmarks).Exists("_MailAutoSig");
            string? regionText = null;
            if (found)
            {
                region = ((dynamic)bookmarks).Item("_MailAutoSig");
                regionRange = ((dynamic)region!).Range;
                regionText = (string?)((dynamic)regionRange!).Text;
            }

            content = ((dynamic)document).Content;
            return (found, regionText, (string?)((dynamic)content!).Text);
        }
        finally
        {
            Release(content);
            Release(regionRange);
            Release(region);
            Release(bookmarks);
        }
    }

    private static (bool? Value, string? Error) TryMso(Func<bool> read)
    {
        try
        {
            return (read(), null);
        }
        catch (Exception ex) when (ex is COMException or RuntimeBinderException or ArgumentException or InvalidCastException)
        {
            return (null, SignatureMenuControl + ": " + ex.GetType().Name + ": " + ex.Message);
        }
    }

    private static (int Pictures, int Linked) CountSignaturePictures(object document)
    {
        object? bookmarks = null;
        object? bookmark = null;
        object? range = null;
        object? shapes = null;
        try
        {
            bookmarks = ((dynamic)document).Bookmarks;
            ((dynamic)bookmarks!).ShowHidden = true;
            if (!(bool)((dynamic)bookmarks!).Exists(ComposeDocument.SignatureBookmark))
            {
                return (0, 0);
            }

            bookmark = ((dynamic)bookmarks!).Item(ComposeDocument.SignatureBookmark);
            range = ((dynamic)bookmark!).Range;
            shapes = ((dynamic)range!).InlineShapes;
            int count = (int)((dynamic)shapes!).Count;
            int linked = 0;
            for (int i = 1; i <= count; i++)
            {
                object? shape = null;
                object? link = null;
                try
                {
                    shape = ((dynamic)shapes!)[i];
                    try
                    {
                        link = ((dynamic)shape!).LinkFormat;
                    }
                    catch (Exception ex) when (ex is COMException or RuntimeBinderException)
                    {
                        link = null;
                    }

                    if (link != null)
                    {
                        linked++;
                    }
                }
                finally
                {
                    Release(link);
                    Release(shape);
                }
            }

            return (count, linked);
        }
        finally
        {
            Release(shapes);
            Release(range);
            Release(bookmark);
            Release(bookmarks);
        }
    }
}

/// <summary>What Outlook's own signature engine gave
/// (<see cref="LiveOutlookTestMailer.ReadSignatureEngine"/>).</summary>
public sealed record OutlookSignatureEngineView(
    string? NewMessageSignature,
    string? ReplyMessageSignature,
    IReadOnlyList<string> Entries,
    string? Error);

/// <summary>Which compose window <see cref="LiveOutlookTestMailer.ReadOutlookOwnSignature"/> opens.</summary>
public enum OutlookComposeKind
{
    /// <summary>A new mail: an item added to the store's Drafts.</summary>
    New,

    /// <summary>A reply: <c>Reply()</c> on a mail of this run.</summary>
    Reply,

    /// <summary>A forward: <c>Forward()</c> on a mail of this run.</summary>
    Forward,
}

/// <summary>
/// What Outlook itself put in a compose window (<see cref="LiveOutlookTestMailer.ReadOutlookOwnSignature"/>): the
/// signature region and the text, the account that sends and for whom (<c>SentOnBehalfOfName</c>), the state of the
/// Signature button, null with <see cref="SignatureMenuError"/> where it could not be read, and Word's view of the
/// signatures.
/// </summary>
public sealed record OutlookOwnSignatureReading(
    OutlookComposeKind Kind,
    string? SendingAccount,
    bool SignatureRegionFound,
    string? SignatureRegionText,
    string? DocumentText,
    bool? SignatureMenuEnabled,
    bool? SignatureMenuVisible,
    string? SignatureMenuError,
    OutlookSignatureEngineView Engine,
    string? Error,
    int EditorAttempts = 0,
    string? OnBehalfOf = null)
{
    /// <summary>A reading that failed, and why.</summary>
    public static OutlookOwnSignatureReading Failed(OutlookComposeKind kind, string? sendingAccount, string error)
    {
        return new OutlookOwnSignatureReading(
            kind, sendingAccount, false, null, null, null, null, null,
            new OutlookSignatureEngineView(null, null, Array.Empty<string>(), "not read"), error);
    }
}
