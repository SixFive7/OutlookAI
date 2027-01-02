// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The mailer's part for Outlook's windows: what is open, and a mail of this run in its own compose window.
/// </summary>
public static partial class LiveOutlookTestMailer
{
    /// <summary>
    /// How many Explorers the running Outlook holds and the folder each shows, in one line for a test's output. It
    /// starts no Outlook: when none runs it says so. But it attaches through the class factory, so it must not be used
    /// while the Outlook it looks at may be closing. Read-only; a failure is a sentence and not an exception.
    /// </summary>
    public static string DescribeExplorers()
    {
        if (!OutlookComSession.IsOutlookProcessRunning())
        {
            return "no OUTLOOK.EXE running - nothing asked";
        }

        try
        {
            return RunSta(() =>
            {
                dynamic? app = null;
                dynamic? explorers = null;
                try
                {
                    app = CreateOutlookApplication();
                    explorers = app.Explorers;
                    int count = (int)explorers.Count;
                    List<string> folders = new List<string>(count);
                    for (int i = 1; i <= count; i++)
                    {
                        dynamic? explorer = null;
                        dynamic? folder = null;
                        try
                        {
                            explorer = explorers.Item(i);
                            folder = explorer.CurrentFolder;
                            folders.Add(folder == null ? "-" : (string)folder.Name);
                        }
                        catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                        {
                            folders.Add("?");
                        }
                        finally
                        {
                            Release(folder);
                            Release(explorer);
                        }
                    }

                    return "explorers=" + count.ToString(CultureInfo.InvariantCulture) + " [" + string.Join(", ", folders) + "]";
                }
                finally
                {
                    Release(explorers);
                    Release(app);
                }
            });
        }
        catch (Exception ex)
        {
            return "unreadable (" + ex.GetType().Name + ")";
        }
    }

    /// <summary>
    /// <c>Explorers.Count</c> of the running Outlook, or null when none runs or it does not answer. Read-only, and not
    /// while that Outlook may be closing (<see cref="DescribeExplorers"/>).
    /// </summary>
    public static int? CountExplorers()
    {
        if (!OutlookComSession.IsOutlookProcessRunning())
        {
            return null;
        }

        try
        {
            return RunSta<int?>(() =>
            {
                dynamic? app = null;
                dynamic? explorers = null;
                try
                {
                    app = CreateOutlookApplication();
                    explorers = app.Explorers;
                    return (int)explorers.Count;
                }
                finally
                {
                    Release(explorers);
                    Release(app);
                }
            });
        }
        catch (Exception)
        {
            return null;
        }
    }

    /// <summary>
    /// How many Explorers the running Outlook holds, whether each one's window is visible, and what
    /// <c>ActiveExplorer()</c> returns, for <c>T2/LivePinWindowTests</c>. Null when no Outlook runs or it does not
    /// answer. Read-only, and not while that Outlook may be closing (<see cref="DescribeExplorers"/>).
    /// </summary>
    public static ExplorerWindowReading? ReadExplorerWindows()
    {
        if (!OutlookComSession.IsOutlookProcessRunning())
        {
            return null;
        }

        try
        {
            return RunSta<ExplorerWindowReading?>(() =>
            {
                dynamic? app = null;
                dynamic? explorers = null;
                object? active = null;
                List<object> held = new List<object>();
                try
                {
                    app = CreateOutlookApplication();
                    explorers = app.Explorers;
                    int count = (int)explorers.Count;
                    int visible = 0;
                    int hidden = 0;
                    int unknown = 0;
                    for (int i = 1; i <= count; i++)
                    {
                        object explorer = explorers.Item(i);
                        held.Add(explorer);
                        bool? shown = WindowVisibility(explorer);
                        if (shown == true)
                        {
                            visible++;
                        }
                        else if (shown == false)
                        {
                            hidden++;
                        }
                        else
                        {
                            unknown++;
                        }
                    }

                    active = (object?)app.ActiveExplorer();
                    return new ExplorerWindowReading(count, visible, hidden, unknown, active == null, active == null ? null : WindowVisibility(active));
                }
                finally
                {
                    Release(active);
                    foreach (object explorer in held)
                    {
                        Release(explorer);
                    }

                    Release(explorers);
                    Release(app);
                }
            });
        }
        catch (Exception)
        {
            return null;
        }
    }

    /// <summary>Whether the Explorer's window is visible, or null when that could not be read.</summary>
    private static bool? WindowVisibility(object explorer)
    {
        IntPtr window = NativeWindows.WindowOf(explorer);
        return window == IntPtr.Zero ? null : NativeWindows.IsWindowVisible(window);
    }

    /// <summary>
    /// What a tagged draft's open compose window holds now: the window's handle, the draft and the signature as
    /// <see cref="ComposeDocument"/> reads them for the add-in and the server, the number of paragraphs in the draft,
    /// the pictures in the signature and how many of them are links to a file, and the paragraphs and pictures of the
    /// whole mail, which show a signature that was put in twice or a picture that was left behind. Null when no open
    /// window shows the draft. Read-only.
    /// </summary>
    public static OpenDraftReading? ReadOpenDraft(string storeDisplayName, string entryIdHex, string uniqueMarker)
    {
        RequireStrongMarker(uniqueMarker);
        LiveArtifactLedger.Record(storeDisplayName, entryIdHex, uniqueMarker, nameof(ReadOpenDraft));
        return RunSta<OpenDraftReading?>(() => WithOpenDraft(storeDisplayName, entryIdHex, uniqueMarker, (inspector, document) =>
        {
            IntPtr window = NativeWindows.WindowOf(inspector);
            int draftEnd = ComposeDocument.FindDraftEnd(document);
            int paragraphs = 0;
            object? range = null;
            object? paragraphList = null;
            try
            {
                range = ((dynamic)document).Range(0, draftEnd);
                paragraphList = ((dynamic)range!).Paragraphs;
                paragraphs = (int)((dynamic)paragraphList!).Count;
            }
            finally
            {
                Release(paragraphList);
                Release(range);
            }

            (int pictures, int linked) = CountSignaturePictures(document);
            object? allParagraphs = null;
            object? allPictures = null;
            try
            {
                allParagraphs = ((dynamic)document).Paragraphs;
                allPictures = ((dynamic)document).InlineShapes;
                return new OpenDraftReading(
                    window,
                    ComposeDocument.ReadDraftText(document),
                    ComposeDocument.ReadSignatureText(document),
                    paragraphs,
                    pictures,
                    linked,
                    (int)((dynamic)allParagraphs!).Count,
                    (int)((dynamic)allPictures!).Count);
            }
            finally
            {
                Release(allPictures);
                Release(allParagraphs);
            }
        }));
    }

    /// <summary>
    /// Closes a tagged draft's open compose window without saving: what was saved stays, and the window's other changes
    /// go. False when no open window shows the draft.
    /// </summary>
    public static bool CloseOpenDraftDiscarding(string storeDisplayName, string entryIdHex, string uniqueMarker)
    {
        RequireStrongMarker(uniqueMarker);
        LiveArtifactLedger.Record(storeDisplayName, entryIdHex, uniqueMarker, nameof(CloseOpenDraftDiscarding));
        return RunSta(() => WithOpenDraftWindow<bool?>(storeDisplayName, entryIdHex, uniqueMarker, inspector =>
        {
            ((dynamic)inspector).Close(1); // olDiscard
            return true;
        }) ?? false);
    }

    /// <summary>
    /// Changes a tagged draft in its open compose window and saves nothing, as a person does who is working in it:
    /// <paramref name="subjectAddition"/> behind the subject, the test mailbox itself as a Cc recipient, and
    /// <paramref name="text"/> before the first line. False, with nothing changed, when no open window shows the draft
    /// or its editor is not there yet.
    /// </summary>
    public static bool ChangeOpenDraftWithoutSaving(string storeDisplayName, string entryIdHex, string uniqueMarker, string subjectAddition, string text)
    {
        RequireStrongMarker(uniqueMarker);
        _ = LiveStoreWriteGuard.Writable(storeDisplayName, StoreWriteKind.Draft, nameof(ChangeOpenDraftWithoutSaving));
        LiveArtifactLedger.Record(storeDisplayName, entryIdHex, uniqueMarker, nameof(ChangeOpenDraftWithoutSaving));
        return RunSta(() => WithOpenDraft<bool?>(storeDisplayName, entryIdHex, uniqueMarker, (inspector, document) =>
        {
            object? item = null;
            object? recipients = null;
            object? recipient = null;
            object? start = null;
            try
            {
                item = ((dynamic)inspector).CurrentItem;
                ((dynamic)item!).Subject = (string)((dynamic)item).Subject + subjectAddition;
                recipients = ((dynamic)item).Recipients;
                recipient = ((dynamic)recipients!).Add(storeDisplayName);
                ((dynamic)recipient!).Type = 2; // olCC
                _ = (bool)((dynamic)recipient).Resolve();
                start = ((dynamic)document).Range(0, 0);
                ((dynamic)start!).InsertBefore(text);
                return true;
            }
            finally
            {
                Release(start);
                Release(recipient);
                Release(recipients);
                Release(item);
            }
        }) ?? false);
    }

    /// <summary>
    /// Runs <paramref name="work"/> on the Word document of a tagged draft's open compose window, after the write guard
    /// and the check of tag and marker. What it changes is stored only when <paramref name="saveAndClose"/> closes the
    /// window with olSave, or when Outlook saves the draft by itself. False when no open window shows the draft.
    /// </summary>
    internal static bool WorkInOpenDraft(
        string storeDisplayName, string entryIdHex, string uniqueMarker, Action<object> work, bool saveAndClose = false)
    {
        LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Draft, nameof(WorkInOpenDraft));
        RequireStrongMarker(uniqueMarker);
        LiveArtifactLedger.Record(storeDisplayName, entryIdHex, uniqueMarker, nameof(WorkInOpenDraft));
        return RunSta(() => WithOpenDraft<bool?>(storeDisplayName, entryIdHex, uniqueMarker, (inspector, document) =>
        {
            work(document);
            if (saveAndClose)
            {
                ((dynamic)inspector).Close(0); // olSave
            }

            return true;
        }) ?? false);
    }

    /// <summary>
    /// Runs <paramref name="work"/> on the mail item of a tagged draft's open compose window, for what a person does
    /// there outside the text: attach a file, or take one off. The same checks as <see cref="WorkInOpenDraft"/>, and
    /// nothing is saved. False when no open window shows the draft.
    /// </summary>
    internal static bool WorkOnOpenDraftItem(string storeDisplayName, string entryIdHex, string uniqueMarker, Action<object, object> work)
    {
        LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Draft, nameof(WorkOnOpenDraftItem));
        RequireStrongMarker(uniqueMarker);
        LiveArtifactLedger.Record(storeDisplayName, entryIdHex, uniqueMarker, nameof(WorkOnOpenDraftItem));
        return RunSta(() => WithOpenDraft<bool?>(storeDisplayName, entryIdHex, uniqueMarker, (inspector, document) =>
        {
            object item = ((dynamic)inspector).CurrentItem;
            try
            {
                work(item, document);
                return true;
            }
            finally
            {
                Release(item);
            }
        }) ?? false);
    }

    /// <summary>
    /// Saves a tagged draft from its open compose window and leaves the window open, as Outlook does by itself every
    /// few minutes. False when no open window shows the draft.
    /// </summary>
    internal static bool SaveOpenDraft(string storeDisplayName, string entryIdHex, string uniqueMarker)
    {
        LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Draft, nameof(SaveOpenDraft));
        RequireStrongMarker(uniqueMarker);
        LiveArtifactLedger.Record(storeDisplayName, entryIdHex, uniqueMarker, nameof(SaveOpenDraft));
        return RunSta(() => WithOpenDraftWindow<bool?>(storeDisplayName, entryIdHex, uniqueMarker, inspector =>
        {
            object item = ((dynamic)inspector).CurrentItem;
            try
            {
                ((dynamic)item).Save();
                return true;
            }
            finally
            {
                Release(item);
            }
        }) ?? false);
    }

    /// <summary>
    /// Runs <paramref name="work"/> on every compose window whose mail carries the tag and this run's marker: its
    /// inspector, its mail and its window. For a draft without a known EntryID, because nobody saved it. Returns how many
    /// there were.
    /// </summary>
    internal static int WorkInTaggedWindows(string storeDisplayName, string uniqueMarker, Action<object, object, IntPtr> work)
    {
        LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Draft, nameof(WorkInTaggedWindows));
        RequireStrongMarker(uniqueMarker);
        return RunSta(() =>
        {
            dynamic app = CreateOutlookApplication();
            object? inspectors = null;
            int worked = 0;
            try
            {
                inspectors = app.Inspectors;
                for (int i = (int)((dynamic)inspectors!).Count; i >= 1; i--)
                {
                    object? inspector = null;
                    object? mail = null;
                    try
                    {
                        inspector = ((dynamic)inspectors).Item(i);
                        mail = ((dynamic)inspector!).CurrentItem;
                        object of = mail!;
                        string? subject = TryRead<string>(() => (string?)((dynamic)of).Subject);
                        if (CarriesSubjectTag(subject) && subject.Contains(uniqueMarker, StringComparison.OrdinalIgnoreCase))
                        {
                            RequireInStore(of, storeDisplayName);
                            work(inspector!, of, NativeWindows.WindowOf(inspector));
                            worked++;
                        }
                    }
                    finally
                    {
                        Release(mail);
                        Release(inspector);
                    }
                }

                return worked;
            }
            finally
            {
                Release(inspectors);
                Release(app);
            }
        });
    }

    /// <summary>Refuses a mail that is in another store. One that was never saved is nowhere yet, and passes.</summary>
    private static void RequireInStore(object mail, string storeDisplayName)
    {
        object? folder = null;
        object? store = null;
        string? name = null;
        try
        {
            folder = ((dynamic)mail).Parent;
            store = ((dynamic)folder!).Store;
            name = (string?)((dynamic)store!).DisplayName;
        }
        catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex) && string.IsNullOrEmpty(ReadOrSayWhy(() => (string?)((dynamic)mail).EntryID)))
        {
            return;
        }
        finally
        {
            Release(store);
            Release(folder);
        }

        if (!string.Equals(name, storeDisplayName, StringComparison.OrdinalIgnoreCase))
        {
            throw new InvalidOperationException("Refusing to work on this mail: it does not lie in the test mailbox.");
        }
    }

    /// <summary>
    /// Runs <paramref name="work"/> on the open compose window that shows the draft with <paramref name="entryIdHex"/>
    /// in <paramref name="storeDisplayName"/>, after the check that its subject carries both the tag and this run's
    /// marker: on its inspector and its document. Default when no open window shows it, or when Word has not loaded the
    /// document yet.
    /// </summary>
    private static T? WithOpenDraft<T>(string storeDisplayName, string entryIdHex, string uniqueMarker, Func<object, object, T> work) =>
        WithOpenDraftWindow<T?>(storeDisplayName, entryIdHex, uniqueMarker, inspector =>
        {
            object? document = null;
            try
            {
                document = TryRead<object>(() => (object?)((dynamic)inspector).WordEditor);
                return document == null ? default : work(inspector, document);
            }
            finally
            {
                Release(document);
            }
        });

    /// <summary>The same on the window alone, which is there before its document is.</summary>
    private static T? WithOpenDraftWindow<T>(string storeDisplayName, string entryIdHex, string uniqueMarker, Func<object, T> work)
    {
        return WithOpenStore<T?>(storeDisplayName, "the open draft", (app, _, store) =>
        {
            object? inspectors = null;
            try
            {
                string storeId = (string)store.StoreID;
                inspectors = app.Inspectors;
                int count = (int)((dynamic)inspectors!).Count;
                for (int i = 1; i <= count; i++)
                {
                    object? inspector = null;
                    object? item = null;
                    object? parent = null;
                    object? itemStore = null;
                    try
                    {
                        inspector = ((dynamic)inspectors!)[i];
                        item = ((dynamic)inspector!).CurrentItem;
                        string? id = TryRead<string>(() => (string?)((dynamic)item!).EntryID);
                        if (!string.Equals(id, entryIdHex, StringComparison.OrdinalIgnoreCase))
                        {
                            continue;
                        }

                        parent = ((dynamic)item!).Parent;
                        itemStore = ((dynamic)parent!).Store;
                        if (!string.Equals((string)((dynamic)itemStore!).StoreID, storeId, StringComparison.OrdinalIgnoreCase))
                        {
                            continue;
                        }

                        string? subject = (string?)((dynamic)item!).Subject;
                        RequireTagged(subject, uniqueMarker, "read the open draft");

                        return work(inspector!);
                    }
                    finally
                    {
                        Release(itemStore);
                        Release(parent);
                        Release(item);
                        Release(inspector);
                    }
                }

                return default;
            }
            finally
            {
                Release(inspectors);
            }
        });
    }
}

/// <summary>What a tagged draft's open compose window holds
/// (<see cref="LiveOutlookTestMailer.ReadOpenDraft"/>).</summary>
public sealed record OpenDraftReading(
    IntPtr Window,
    string DraftText,
    string SignatureText,
    int DraftParagraphs,
    int SignaturePictures,
    int SignaturePicturesLinked,
    int MailParagraphs,
    int MailPictures);
