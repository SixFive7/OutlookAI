// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Runtime.InteropServices;
using Microsoft.CSharp.RuntimeBinder;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;

namespace OutlookAI.RemediationTools;

/// <summary>
/// The COM half of the corpus generator, and the only half that touches a mailbox. Every decision - which store
/// is acceptable, what item N looks like, which items may be deleted, whether the dates it wrote are real - is
/// made by the pure types beside it (<see cref="CorpusSafety"/>, <see cref="CorpusPlan"/>,
/// <see cref="CorpusDateFidelity"/>, <see cref="CorpusManifest"/>), which T1 tests without Outlook. This class
/// opens, creates, saves, reads back, deletes and releases.
/// <para>
/// It runs on one STA thread, releases every COM reference, selects with a <c>GetTable</c> LIKE prefilter and
/// an ordinal re-check, and writes to items addressed by EntryID. A build of tens of thousands of items runs in
/// one STA session with its folders resolved once: a session per item would spend more time starting Outlook
/// objects than writing mail.
/// </para>
/// <para>
/// Every loop steps through a <see cref="ComStaCheckpoint"/>. .NET cannot stop a thread safely from outside, so
/// a loop that does not step cannot be stopped, and would go on creating and deleting items after its caller
/// was told the run had failed. <see cref="ComStaRunner"/> says what the caller is told when a stop is not
/// acknowledged.
/// </para>
/// </summary>
public static partial class ComCorpusMailbox
{
    /// <summary>PR_MESSAGE_DELIVERY_TIME - what MailItem.ReceivedTime and urn:schemas:httpmail:datereceived read.</summary>
    private const string PrMessageDeliveryTime = "http://schemas.microsoft.com/mapi/proptag/0x0E060040";

    private const string PrConversationIndex = "http://schemas.microsoft.com/mapi/proptag/0x00710102";

    /// <summary>Default-folder id for Drafts - where Outlook files an unsent item whatever folder it was added to.</summary>
    private const int DraftsFolderId = 16;

    /// <summary>
    /// The store's default folder <paramref name="folderId"/>, looked up without creating it
    /// (<see cref="CorpusDefaultFolders.Resolve"/>, over the product's <see cref="SpecialFolders"/>) and
    /// returned only when a person can see it (<see cref="IsVisibleFolder"/>). Null otherwise:
    /// <paramref name="resolution"/> says whether the store has no such folder or could not say, and
    /// <paramref name="invisible"/> that it named one outside the visible tree, which is what the Inbox of a
    /// PST attached with <c>AddStoreEx</c> resolves to. The caller releases what it gets.
    /// </summary>
    private static dynamic? ResolveVisibleDefaultFolder(
        object storeObject, int folderId, out OutlookComSession.DefaultFolderResolution resolution, out bool invisible)
    {
        dynamic store = storeObject;
        invisible = false;
        dynamic? session = null;
        try
        {
            session = store.Session;
            string? storeId = TryRead<string>(() => (string)store.StoreID);
            var special = new ComSpecialFolderStore(storeObject, (object)session!, storeId);
            resolution = CorpusDefaultFolders.Resolve(special, folderId, out object? folder);
            if (resolution != OutlookComSession.DefaultFolderResolution.Resolved)
            {
                return null;
            }

            if (!IsVisibleFolder(storeObject, folder!))
            {
                invisible = true;
                Release(folder);
                return null;
            }

            return folder;
        }
        finally
        {
            Release(session);
        }
    }

    /// <summary>
    /// Whether <paramref name="folderObject"/> is a named folder under the store's root folder. It collects
    /// what <see cref="CorpusFolderVisibility.IsVisible"/> decides on by walking <c>Folder.Parent</c> up to the
    /// root folder, or to anything that is not a folder. Read-only.
    /// </summary>
    private static bool IsVisibleFolder(object storeObject, object folderObject)
    {
        dynamic store = storeObject;
        dynamic folder = folderObject;
        string? rootId = null;
        dynamic? root = null;
        try
        {
            root = store.GetRootFolder();
            rootId = TryRead<string>(() => (string)root!.EntryID);
        }
        catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
        {
            rootId = null;
        }
        finally
        {
            Release(root);
        }

        string? name = TryRead<string>(() => (string)folder.Name);
        var ancestors = new List<string?>();
        object? parent = TryRead<object>(() => (object)folder.Parent);
        try
        {
            for (int depth = 0; depth < 32 && parent != null; depth++)
            {
                object current = parent;
                string? id = TryRead<string>(() => (string)((dynamic)current).EntryID);
                ancestors.Add(id);
                if (id == null || string.Equals(id, rootId, StringComparison.OrdinalIgnoreCase))
                {
                    break;
                }

                parent = TryRead<object>(() => (object)((dynamic)current).Parent);
                Release(current);
            }
        }
        finally
        {
            Release(parent);
        }

        return CorpusFolderVisibility.IsVisible(name, ancestors, rootId);
    }

    /// <summary>
    /// The folder a build files default folder <paramref name="folderId"/>'s items in, never by a lookup that
    /// creates one: the store's own default folder when it is visible
    /// (<see cref="ResolveVisibleDefaultFolder"/>); else the root child named
    /// <see cref="CorpusFolderIds.StandInName"/> for it; else, only when <paramref name="create"/>, a new such
    /// stand-in - a Calendar, Contacts or Tasks folder for an undated kind, a mail folder for the rest. Null
    /// when the store cannot say whether it has the default folder, or has neither and nothing was to be
    /// created. <paramref name="isStandIn"/> says which was returned; the caller releases it.
    /// <para>
    /// So a store keeps its own shape. The bystander, a PST attached with <c>AddStoreEx</c>, is the testbed's
    /// store without arrival folders, and <c>Store.GetDefaultFolder</c> would create some of them in it. A
    /// stand-in is a visible folder whose name carries <see cref="CorpusManifest.CreatedFolderPrefix"/>, which
    /// only this builder writes, and the build records it in the manifest so a teardown removes it. A probe
    /// makes the same stand-in when it needs a target, and the build adopts it by name.
    /// </para>
    /// </summary>
    private static dynamic? ResolveTargetFolder(
        object storeObject,
        int folderId,
        bool create,
        out bool isStandIn,
        out OutlookComSession.DefaultFolderResolution resolution)
    {
        dynamic store = storeObject;
        isStandIn = false;
        dynamic? folder = ResolveVisibleDefaultFolder(storeObject, folderId, out resolution, out _);
        if (folder != null)
        {
            return folder;
        }

        if (resolution == OutlookComSession.DefaultFolderResolution.Unreadable)
        {
            return null;
        }

        // Absent or invisible: either way the build files in a stand-in.
        isStandIn = true;
        string name = CorpusFolderIds.StandInName(folderId);
        dynamic? root = null;
        dynamic? children = null;
        try
        {
            root = store.GetRootFolder();
            children = root!.Folders;
            int count = (int)children!.Count;
            for (int i = 1; i <= count; i++)
            {
                dynamic child = children[i];
                if (string.Equals(TryRead<string>(() => (string)child.Name), name, StringComparison.Ordinal))
                {
                    return child;
                }

                Release(child);
            }

            if (!create)
            {
                return null;
            }

            // Folders.Add with the kind's own OlDefaultFolders value - 9, 10 or 13 - makes the stand-in a
            // Calendar, Contacts or Tasks folder. Every other stand-in is a plain mail folder.
            return CorpusItemKinds.UndatedKindOfFolder(folderId) != null
                ? children.Add(name, folderId)
                : children.Add(name);
        }
        finally
        {
            Release(children);
            Release(root);
        }
    }

    private static T? TryRead<T>(Func<T> read)
        where T : class
    {
        try
        {
            return read();
        }
        catch (Exception ex) when (ex is COMException or RuntimeBinderException or InvalidCastException)
        {
            return null;
        }
    }

    private static T? TryReadStruct<T>(Func<T> read)
        where T : struct
    {
        try
        {
            return read();
        }
        catch (Exception ex) when (ex is COMException or RuntimeBinderException or InvalidCastException)
        {
            return null;
        }
    }

    /// <summary>
    /// The store with this display name, or null. Every operation looks it up again, so the name has to mean one store each
    /// time: a store that will not open or say its name, or a second one of this name, ends the run. Otherwise the store that
    /// was judged and the one that is written could be two.
    /// <para>
    /// It takes no <see cref="ComStaCheckpoint"/>, unlike the loops in this class. A profile holds a handful of
    /// stores, so the walk is short, and a cancelled one would have to return null, which callers report as
    /// "Store not found" - a false cause for a run that timed out.
    /// </para>
    /// </summary>
    public static object? FindStore(object stores, string storeDisplayName)
    {
        object? found = null;
        try
        {
            foreach (StoreSlot slot in StoreWalker.Walk(stores))
            {
                string name = (slot.Opened ? TryRead<string>(() => (string)((dynamic)slot.Store!).DisplayName) : null)
                    ?? throw new InvalidOperationException("Store " + slot.Position + " of the profile would not open or say its name ("
                        + (slot.OpenFailure ?? "no name") + "), so nothing says which store '" + storeDisplayName + "' is.");
                if (!string.Equals(name, storeDisplayName, StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }

                if (found != null)
                {
                    throw new InvalidOperationException("Two stores of the profile are called '" + storeDisplayName + "', so the name does not say which one.");
                }

                found = slot.Take();
            }

            return found;
        }
        catch
        {
            Release(found);
            throw;
        }
    }

    private static dynamic CreateOutlookApplication() => OutlookAutomation.CreateApplication();

    /// <summary>
    /// The one way a corpus operation reaches Outlook: on the STA, under <paramref name="workSilence"/>, with
    /// Outlook, its namespace bound for the cold start and the profile's stores, handed to
    /// <paramref name="work"/> and released afterwards, whatever it did. What else an operation opens it
    /// releases itself.
    /// </summary>
    private static T WithOutlook<T>(string operation, TimeSpan? workSilence, Func<dynamic, dynamic, ComStaCheckpoint, T> work)
    {
        return RunSta(operation, workSilence, checkpoint =>
        {
            dynamic app = CreateOutlookApplication();
            object? ns = null;
            object? stores = null;
            try
            {
                ns = BindNamespace(app, checkpoint);
                stores = ((dynamic)ns).Stores;
                return work(ns!, stores!, checkpoint);
            }
            finally
            {
                Release(stores);
                Release(ns);
                Release(app);
            }
        });
    }

    /// <summary>
    /// <see cref="WithOutlook"/> for an operation that works in one store: the store called
    /// <paramref name="storeDisplayName"/>, handed to <paramref name="work"/> and released before the stores,
    /// the namespace and Outlook. When it is missing and <paramref name="notFound"/> is given, the run is
    /// refused as "Store not found for <paramref name="notFound"/>."; without it, <paramref name="work"/> gets
    /// null.
    /// </summary>
    private static T WithCorpusStore<T>(
        string operation,
        TimeSpan? workSilence,
        string storeDisplayName,
        string? notFound,
        Func<dynamic, dynamic, ComStaCheckpoint, T> work)
    {
        return WithOutlook(operation, workSilence, (ns, stores, checkpoint) =>
        {
            object? store = FindStore((object)stores, storeDisplayName);
            try
            {
                if (store == null && notFound != null)
                {
                    throw new InvalidOperationException("Store not found for " + notFound + ".");
                }

                // Null only when notFound is null: those operations report a missing store themselves.
                return work((object)ns, store!, checkpoint);
            }
            finally
            {
                Release(store);
            }
        });
    }

    /// <summary>
    /// Runs <paramref name="work"/> on its own STA thread under two bounds: a cold-start allowance, and
    /// <paramref name="workSilence"/>, how long the run may go without a safe point once Outlook has answered.
    /// <see cref="ComStaBudget"/> says why the two are separate, and <see cref="ComStaRunner"/> what happens
    /// when one expires.
    /// <para>
    /// The build, the teardown, the scan and the enrichment read-back pass null: a corpus of tens of thousands
    /// of items takes hours, and abandoning a build in the middle of a write leaves an item without a manifest
    /// line. They still have the cold-start allowance, so an Outlook that never answers ends in an error and
    /// not in an endless wait.
    /// </para>
    /// </summary>
    private static T RunSta<T>(string operation, TimeSpan? workSilence, Func<ComStaCheckpoint, T> work)
        => ComStaRunner.Run(operation, ComStaBudget.For(workSilence), work);

    /// <summary>
    /// Binds the MAPI namespace, reads the name of the profile it bound, and tells
    /// <paramref name="checkpoint"/> that the cold start is over.
    /// <para>
    /// From then on the work bound counts instead of the cold-start allowance. The profile name goes along
    /// because this tool logs on with the default profile and not with whatever Outlook a person has open, so a
    /// refusal has to say which profile it judged.
    /// </para>
    /// </summary>
    private static dynamic BindNamespace(dynamic app, ComStaCheckpoint checkpoint)
    {
        dynamic ns = app.GetNamespace("MAPI");

        // Read inside the cold start, because the first property read off a just-started Outlook is part of the
        // start. A name that cannot be read is reported as unknown and does not fail the run.
        checkpoint.OutlookBound(TryRead<string>(() => (string)ns.CurrentProfileName));
        return ns;
    }

    private static void Release(object? comObject) => ComObjects.Release(comObject);
}
