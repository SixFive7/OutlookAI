// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;

using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Com
{
    /// <summary>What is known of a mailbox or data file. Holds no COM object.</summary>
    public sealed class ComStoreInfo
    {
        public ComStoreInfo(string displayName, string storeId)
        {
            DisplayName = displayName;
            StoreId = storeId;
        }

        /// <summary>The name in Outlook's folder pane.</summary>
        public string DisplayName { get; }

        /// <summary>The StoreID in hexadecimal, the second argument of <c>Namespace.GetItemFromID</c>.</summary>
        public string StoreId { get; }
    }

    /// <summary>One item of a walk through a mailbox. Holds no COM object.</summary>
    public sealed class ComWalkedItem
    {
        public ComWalkedItem(string entryId, string? subject, string? body, DateTime? receivedTime, string folderPath, int itemClass)
        {
            EntryId = entryId;
            Subject = subject;
            Body = body;
            ReceivedTime = receivedTime;
            FolderPath = folderPath;
            ItemClass = itemClass;
        }

        /// <summary>The EntryID in hexadecimal.</summary>
        public string EntryId { get; }

        /// <summary>The subject; null when the item has none.</summary>
        public string? Subject { get; }

        /// <summary>The plain text. Ask for it only in the test mailbox.</summary>
        public string? Body { get; }

        /// <summary>When it came in, in UTC; null for one that never did, such as a draft.</summary>
        public DateTime? ReceivedTime { get; }

        /// <summary>The folder's path within the mailbox, its parts joined with '/'.</summary>
        public string FolderPath { get; }

        /// <summary>The OlObjectClass value (43 = olMail).</summary>
        public int ItemClass { get; }
    }

    // What only the live tests call: no tool reaches it.
    public sealed partial class OutlookComSession
    {
        /// <summary>
        /// How the last connection in this process went. The live tests measure the wait for Outlook to settle by it.
        /// </summary>
        public static OutlookConnectTrace? LastConnectTrace => System.Threading.Volatile.Read(ref _lastConnectTrace);

        /// <summary>
        /// How the last draft got its Word editor, "Direct" or "Promote"; null before the first. For the live tests.
        /// </summary>
        public string? LastEditorRoute => _editorGate?.LastRoute?.ToString();

        /// <summary>
        /// Whether this session's reference to the pin still works, which <see cref="ComposeSurfacePinned"/> cannot
        /// say: "none", "held", "separated" (the reference was released somewhere else) or "unreachable (...)". For the
        /// live tests; nothing decides by it.
        /// </summary>
        public string DescribeLifetimePin()
        {
            EnsureNotDisposed();
            return _runner.Run(() =>
            {
                if (_composeSurfacePin == null)
                {
                    return "none";
                }

                try
                {
                    _ = (string?)((dynamic)_composeSurfacePin).Caption;
                    return "held";
                }
                catch (InvalidComObjectException)
                {
                    return "separated";
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    return "unreachable (" + ex.GetType().Name + ")";
                }
            });
        }

        /// <summary>
        /// Closes every Explorer when no window of Outlook is visible, and returns how many it closed. Returns 0 as
        /// soon as one is visible, because a window that a person can see is not for this method to close.
        /// <para>
        /// Closing the last Explorer ends an Outlook without a window. The live tests need such an end, and the pin
        /// prevents it otherwise.
        /// </para>
        /// </summary>
        public int TryCloseInvisibleExplorers()
        {
            EnsureNotDisposed();
            return _runner.Run(() =>
            {
                if (ComposeSurface.CountUserVisibleWindows() > 0)
                {
                    return 0;
                }

                object? explorers = null;
                try
                {
                    explorers = ((dynamic)_application!).Explorers;
                    int count = (int)((dynamic)explorers!).Count;
                    int closed = 0;

                    // From the last to the first: closing an Explorer takes it out of the collection.
                    for (int i = count; i >= 1; i--)
                    {
                        object? explorer = null;
                        try
                        {
                            explorer = ((dynamic)explorers!).Item(i);
                            ((dynamic)explorer!).Close();
                            closed++;
                        }
                        catch (Exception ex) when (IsComCallFailure(ex))
                        {
                        }
                        finally
                        {
                            Release(explorer);
                        }
                    }

                    ComposeSurface.ForgetPin(_composeSurfacePin);
                    Release(_composeSurfacePin);
                    _composeSurfacePin = null;
                    _ownPinWindow = 0;
                    ComposeSurfacePinned = false;
                    if (_outlookStamp is ProcessStamp outlook)
                    {
                        // Every hidden Explorer is closed, and the recorded pin is one of them.
                        _ = _registry.Update(
                            state =>
                            {
                                SessionRegistryRules.PinClosed(state, outlook, 0);
                                return 0;
                            },
                            out RegistryAccess access);
                        LastRegistryAccess = access.ToString();
                    }

                    return closed;
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    return 0;
                }
                finally
                {
                    Release(explorers);
                }
            });
        }

        /// <summary>Lists the stores of the open profile.</summary>
        public IReadOnlyList<ComStoreInfo> GetStores()
        {
            EnsureNotDisposed();
            return _runner.Run(() =>
            {
                dynamic ns = _namespace!;
                List<ComStoreInfo> result = new List<ComStoreInfo>();
                object stores = ns.Stores;
                try
                {
                    foreach (StoreSlot slot in StoreWalker.Walk(stores))
                    {
                        // A store that does not open gets a label and the list goes on.
                        if (!slot.Opened)
                        {
                            result.Add(new ComStoreInfo(StoreNaming.LabelForUnopenedStore(slot.Position), string.Empty));
                            continue;
                        }

                        object store = slot.Store!;
                        string? name = TryGetString(() => (string?)((dynamic)store).DisplayName);
                        result.Add(new ComStoreInfo(
                            string.IsNullOrEmpty(name) ? StoreNaming.LabelForUnnamedStore(slot.Position) : name!,
                            TryGetString(() => (string?)((dynamic)store).StoreID) ?? string.Empty));
                    }
                }
                finally
                {
                    Release(stores);
                }

                return (IReadOnlyList<ComStoreInfo>)result;
            });
        }

        /// <summary>
        /// Opens an item and returns the file names of its attachments. Do not log them for a mailbox of a person.
        /// </summary>
        public IReadOnlyList<string>? TryGetAttachmentFileNames(string entryIdHex, string? storeId, out string? error)
        {
            EnsureNotDisposed();
            string? capturedError = null;
            IReadOnlyList<string>? result = _runner.Run<IReadOnlyList<string>?>(() =>
            {
                object? itemObject = null;
                object? attachments = null;
                try
                {
                    itemObject = OpenItem(entryIdHex, storeId);
                    dynamic item = itemObject!;
                    attachments = item.Attachments;
                    dynamic attachmentCollection = attachments!;
                    int count = attachmentCollection.Count;
                    List<string> names = new List<string>(count);
                    for (int i = 1; i <= count; i++)
                    {
                        object? attachment = null;
                        try
                        {
                            attachment = attachmentCollection[i];
                            names.Add((string)((dynamic)attachment!).FileName);
                        }
                        catch (Exception ex) when (IsRefusal(ex))
                        {
                            // Some kinds of attachment have no file name.
                        }
                        finally
                        {
                            Release(attachment);
                        }
                    }

                    return (IReadOnlyList<string>?)names;
                }
                catch (Exception ex) when (IsRefusal(ex))
                {
                    capturedError = DescribeComFailure(ex);
                    return null;
                }
                finally
                {
                    Release(attachments);
                    Release(itemObject);
                }
            });

            error = capturedError;
            return result;
        }

        /// <summary>
        /// How many items wait in the Outbox of all stores together; -1 when that could not be counted, which a caller
        /// treats as "not safe to quit Outlook". A store without an Outbox is passed over.
        /// <see cref="SpecialFolders.Resolve"/> looks it up without making one.
        /// </summary>
        public int CountOutboxItems()
        {
            EnsureNotDisposed();
            return _runner.Run(() =>
            {
                dynamic ns = _namespace!;
                object? stores = null;
                try
                {
                    stores = (object)ns.Stores;
                    int total = 0;
                    foreach (StoreSlot slot in StoreWalker.Walk(stores!))
                    {
                        // Nobody can read the Outbox of a store that does not open. It counts as none, and its unsent
                        // mail is still there when the store opens again.
                        if (!slot.Opened)
                        {
                            continue;
                        }

                        object store = slot.Store!;
                        object? outbox = null;
                        try
                        {
                            string? storeId = TryGetString(() => (string?)((dynamic)store).StoreID);
                            ComSpecialFolderStore special = new ComSpecialFolderStore(store, (object)ns, storeId);
                            if (SpecialFolders.Resolve(special, SpecialFolders.OlFolderOutbox, out outbox, out _)
                                != DefaultFolderResolution.Resolved)
                            {
                                continue;
                            }

                            object found = outbox!;
                            int? count = ComObjects.TryCount(() => ((dynamic)found).Items);
                            if (count == null)
                            {
                                return -1;
                            }

                            total += count.Value;
                        }
                        finally
                        {
                            Release(outbox);
                        }
                    }

                    return total;
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    return -1;
                }
                finally
                {
                    Release(stores);
                }
            });
        }

        /// <summary>Ends a search in Outlook's window. For the live tests.</summary>
        public bool TryClearSearch(out string? error)
        {
            EnsureNotDisposed();
            string? capturedError = null;
            bool result = _runner.Run(() =>
            {
                object? explorer = null;
                try
                {
                    explorer = ((dynamic)_application!).ActiveExplorer();
                    if (explorer == null)
                    {
                        capturedError = "NoActiveExplorer";
                        return false;
                    }

                    ((dynamic)explorer).ClearSearch();
                    return true;
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    capturedError = DescribeComFailure(ex);
                    return false;
                }
                finally
                {
                    Release(explorer);
                }
            });

            error = capturedError;
            return result;
        }

        /// <summary>The state of the active window; null when there is none. For the live tests.</summary>
        public ComExplorerState? TryGetActiveExplorerState(out string? error)
        {
            EnsureNotDisposed();
            string? capturedError = null;
            ComExplorerState? result = _runner.Run<ComExplorerState?>(() =>
            {
                object? explorer = null;
                try
                {
                    explorer = ((dynamic)_application!).ActiveExplorer();
                    if (explorer == null)
                    {
                        capturedError = "NoActiveExplorer";
                        return null;
                    }

                    return SnapshotExplorer(explorer);
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    capturedError = DescribeComFailure(ex);
                    return null;
                }
                finally
                {
                    Release(explorer);
                }
            });

            error = capturedError;
            return result;
        }

        /// <summary>The open mail windows with the EntryID of what each shows. For the live tests.</summary>
        public IReadOnlyList<ComInspectorInfo> GetOpenInspectors()
        {
            EnsureNotDisposed();
            return _runner.Run(() =>
            {
                List<ComInspectorInfo> result = new List<ComInspectorInfo>();
                try
                {
                    FindInspector(_application!, (_, item) =>
                    {
                        dynamic current = item;
                        result.Add(new ComInspectorInfo(
                            TryGetString(() => (string?)current.EntryID),
                            TryGetString(() => (string?)current.Subject),
                            ComObjects.TryGetValue(() => (int)current.Class)));
                        return false;
                    });
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    // Outlook gave no list of windows.
                }

                return (IReadOnlyList<ComInspectorInfo>)result;
            });
        }

        /// <summary>
        /// Closes the window that shows this item and saves nothing. For the live tests, which close only windows they
        /// opened.
        /// </summary>
        public bool TryCloseInspectorByEntryId(string entryIdHex, out string? error)
        {
            EnsureNotDisposed();
            if (string.IsNullOrWhiteSpace(entryIdHex))
            {
                throw new ArgumentException("EntryID must not be blank.", nameof(entryIdHex));
            }

            string? capturedError = null;
            bool result = _runner.Run(() =>
            {
                try
                {
                    bool closed = FindInspector(_application!, (inspector, item) =>
                    {
                        if (!SameId(TryGetString(() => (string?)((dynamic)item).EntryID), entryIdHex))
                        {
                            return false;
                        }

                        ((dynamic)inspector).Close(1); // 1 = olDiscard
                        return true;
                    });
                    capturedError = closed ? null : "InspectorNotFound";
                    return closed;
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    capturedError = DescribeComFailure(ex);
                    return false;
                }
            });

            error = capturedError;
            return result;
        }

        /// <summary>
        /// Whether a pane of Outlook's window shows (OlPane: 4 = navigation pane, 5 = to-do bar). For the live tests.
        /// </summary>
        public bool? TryGetExplorerPaneVisible(int pane, out string? error)
        {
            EnsureNotDisposed();
            string? capturedError = null;
            bool? result = _runner.Run<bool?>(() =>
            {
                object? explorer = null;
                try
                {
                    explorer = ((dynamic)_application!).ActiveExplorer();
                    if (explorer == null)
                    {
                        capturedError = "NoActiveExplorer";
                        return null;
                    }

                    return (bool)((dynamic)explorer).IsPaneVisible(pane);
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    capturedError = DescribeComFailure(ex);
                    return null;
                }
                finally
                {
                    Release(explorer);
                }
            });

            error = capturedError;
            return result;
        }

        /// <summary>
        /// Shows or hides a pane of Outlook's window. The live tests hide the navigation pane before a screenshot, so
        /// that no folder names of another mailbox are in it.
        /// </summary>
        public bool TrySetExplorerPaneVisible(int pane, bool visible, out string? error)
        {
            EnsureNotDisposed();
            string? capturedError = null;
            bool result = _runner.Run(() =>
            {
                object? explorer = null;
                try
                {
                    explorer = ((dynamic)_application!).ActiveExplorer();
                    if (explorer == null)
                    {
                        capturedError = "NoActiveExplorer";
                        return false;
                    }

                    ((dynamic)explorer).ShowPane(pane, visible);
                    return true;
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    capturedError = DescribeComFailure(ex);
                    return false;
                }
                finally
                {
                    Release(explorer);
                }
            });

            error = capturedError;
            return result;
        }

        /// <summary>
        /// The HTML of a mail as it is stored. The live tests need it to see that the text of a draft stands above an
        /// unbroken signature.
        /// </summary>
        public string? TryGetHtmlBody(string entryIdHex, string? storeId, out string? error)
        {
            EnsureNotDisposed();
            if (string.IsNullOrWhiteSpace(entryIdHex))
            {
                throw new ArgumentException("EntryID must not be blank.", nameof(entryIdHex));
            }

            string? capturedError = null;
            string? result = _runner.Run<string?>(() =>
            {
                object? itemObject = null;
                try
                {
                    itemObject = OpenItem(entryIdHex, storeId);
                    return TryGetString(() => (string?)((dynamic)itemObject!).HTMLBody);
                }
                catch (Exception ex) when (IsRefusal(ex))
                {
                    capturedError = DescribeComFailure(ex);
                    return null;
                }
                finally
                {
                    Release(itemObject);
                }
            });

            error = capturedError;
            return result;
        }

        /// <summary>
        /// The EntryID and the name of one of a store's default folders (6 = Inbox, 16 = Drafts). The live tests
        /// compare by the EntryID, because the names are in Outlook's language. Makes nothing: the error is
        /// <c>DefaultFolderAbsent</c> when the store has no such folder, and <c>DefaultFolderUnreadable</c> when that
        /// could not be found out.
        /// </summary>
        public ComDefaultFolderInfo? TryGetDefaultFolderInfo(string storeDisplayName, int olDefaultFolderId, out string? error)
        {
            EnsureNotDisposed();
            if (string.IsNullOrWhiteSpace(storeDisplayName))
            {
                throw new ArgumentException("Store display name must not be blank.", nameof(storeDisplayName));
            }

            string? capturedError = null;
            ComDefaultFolderInfo? result = _runner.Run<ComDefaultFolderInfo?>(() =>
            {
                dynamic? store = FindStore(storeDisplayName, null, out capturedError);
                if (store == null)
                {
                    return null;
                }

                object? folder = null;
                try
                {
                    string? storeId = TryGetString(() => (string?)store.StoreID);
                    ComSpecialFolderStore special = new ComSpecialFolderStore((object)store, _namespace!, storeId);
                    DefaultFolderResolution resolution = SpecialFolders.Resolve(special, olDefaultFolderId, out folder, out _);
                    if (resolution != DefaultFolderResolution.Resolved)
                    {
                        capturedError = resolution == DefaultFolderResolution.Absent
                            ? "DefaultFolderAbsent"
                            : "DefaultFolderUnreadable";
                        return null;
                    }

                    dynamic f = folder!;
                    return new ComDefaultFolderInfo((string)f.EntryID, (string)f.Name);
                }
                catch (Exception ex) when (IsRefusal(ex))
                {
                    capturedError = DescribeComFailure(ex);
                    return null;
                }
                finally
                {
                    Release(folder);
                    Release(store);
                }
            });

            error = capturedError;
            return result;
        }

        /// <summary>
        /// For the live tests: reads every mail of a store, with its text. Only for the small test mailbox, because in
        /// a large one it takes very long.
        /// </summary>
        public IReadOnlyList<ComWalkedItem> WalkStoreMailItems(string storeDisplayName)
        {
            EnsureNotDisposed();
            if (string.IsNullOrWhiteSpace(storeDisplayName))
            {
                throw new ArgumentException("Store display name must not be blank.", nameof(storeDisplayName));
            }

            return _runner.Run(() =>
            {
                List<ComWalkedItem> result = new List<ComWalkedItem>();
                dynamic? store = FindStore(storeDisplayName, null, out string? storeError);
                if (store == null)
                {
                    throw new InvalidOperationException("Store not found by display name (" + storeError + ").");
                }

                object? root = null;
                try
                {
                    root = store.GetRootFolder();
                    FolderWalk walk = new FolderWalk(folder =>
                    {
                        AddMails(folder, result);
                        return true;
                    });
                    walk.From(root!);
                    if (walk.NotRead.Count > 0)
                    {
                        throw new InvalidOperationException(
                            "Outlook did not open every folder: " + ComNotRead.Join(walk.NotRead));
                    }
                }
                finally
                {
                    Release(root);
                    Release(store);
                }

                return (IReadOnlyList<ComWalkedItem>)result;
            });
        }

        private static void AddMails(WalkedFolder folder, List<ComWalkedItem> result)
        {
            object? items = null;
            try
            {
                items = ((dynamic)folder.Folder).Items;
                dynamic itemCollection = items!;
                int itemCount = itemCollection.Count;
                for (int i = 1; i <= itemCount; i++)
                {
                    object? item = null;
                    try
                    {
                        item = itemCollection[i];
                        if (!IsMailItem(item!))
                        {
                            continue;
                        }

                        dynamic mail = item!;

                        string entryId = (string)mail.EntryID;
                        string? subject = TryGetString(() => (string?)mail.Subject);
                        string? body = TryGetString(() => (string?)mail.Body);
                        result.Add(new ComWalkedItem(entryId, subject, body, ReceivedUtc(item), folder.Path, OlMailItemClass));
                    }
                    finally
                    {
                        Release(item);
                    }
                }
            }
            finally
            {
                Release(items);
            }
        }
    }
}
