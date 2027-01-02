// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;

using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Com
{
    // What the user gets to see: a mail in its window, a folder, and the results of a search.
    public sealed partial class OutlookComSession
    {
        /// <summary>
        /// For open_in_outlook: opens an item in a window of its own, on a monitor (<see cref="OpenedWindows"/>). Works
        /// without a main window too. Returns what was opened, or null with a reason that holds nothing of the mail.
        /// </summary>
        public ComOpenResult? TryDisplayItem(string entryIdHex, string? storeId, out string? error)
        {
            EnsureNotDisposed();
            if (string.IsNullOrWhiteSpace(entryIdHex))
            {
                throw new ArgumentException("EntryID must not be blank.", nameof(entryIdHex));
            }

            string? capturedError = null;
            ComOpenResult? result = _runner.Run<ComOpenResult?>(() =>
            {
                object? itemObject = null;
                bool displayStarted = false;
                try
                {
                    // Only a failure to open the item gives ItemNotFound, because the caller then tries the other stores.
                    // Display puts a window on the screen and can mark the mail as read, so it may not be tried again in
                    // each store.
                    capturedError = OpenMailItem(entryIdHex, storeId, out itemObject, anyClass: true);
                    if (capturedError != null)
                    {
                        return null;
                    }

                    ComOpenResult snapshot = Snapshot(itemObject!);
                    object item = itemObject!;
                    displayStarted = true;
                    OpenedWindows.Open(() => ((dynamic)item).Display());
                    return snapshot;
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    capturedError = FailureOfChange(displayStarted, ex);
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

        /// <summary>Whether a window shows on the screen. The tests put another answer here: no window shows where they run.</summary>
        private readonly Func<IntPtr, bool> _isOnScreen = NativeWindows.IsWindowVisible;

        /// <summary><see cref="OpenDraftWindow.MailIn"/> of this Outlook. Runs on the STA thread.</summary>
        private object? MailInItsWindow(object mail, out IntPtr window, out object? mainWindow, out string? notRead) =>
            OpenDraftWindow.MailIn(_application!, mail, _isOnScreen, out window, out mainWindow, out notRead);

        /// <summary>
        /// Hands each open mail window and its item to <paramref name="found"/> until that says yes, and returns
        /// whether it did. A window whose item does not read is passed over, or ends it with yes when
        /// <paramref name="unreadCounts"/>. Throws when Outlook gives no list of windows. Runs on the STA thread.
        /// </summary>
        private static bool FindInspector(object application, Func<object, object, bool> found, bool unreadCounts = false)
        {
            object? inspectors = null;
            try
            {
                inspectors = ((dynamic)application).Inspectors;
                dynamic collection = (dynamic)inspectors!;
                int count = collection.Count;
                for (int i = 1; i <= count; i++)
                {
                    object? inspector = null;
                    object? item = null;
                    try
                    {
                        inspector = collection[i];
                        item = ((dynamic)inspector!).CurrentItem;
                        if (found(inspector!, item!))
                        {
                            return true;
                        }
                    }
                    catch (Exception ex) when (IsComCallFailure(ex))
                    {
                        if (unreadCounts)
                        {
                            return true;
                        }
                    }
                    finally
                    {
                        Release(item);
                        Release(inspector);
                    }
                }

                return false;
            }
            finally
            {
                Release(inspectors);
            }
        }

        /// <summary>The pause before a window is asked again which folder it shows.</summary>
        private const int ExplorerFolderSettleDelayMs = 250;

        /// <summary>How often a window is asked again before it counts as showing another folder.</summary>
        private const int ExplorerFolderSettleAttempts = 6;

        /// <summary>
        /// Sends a window to a folder and returns its state once it shows that folder, or null with what it shows
        /// instead. A window that was just made can show no folder for a moment. The wait pumps messages, because the
        /// window needs them to get there: <c>Thread.Sleep</c> on this thread would stop it. Runs on the STA thread;
        /// internal for the tests.
        /// </summary>
        internal static ComExplorerState? ShowFolder(object explorer, object folder, out string? error)
        {
            string? asked = TryReadFolderEntryId(folder);
            ((dynamic)explorer).CurrentFolder = folder;
            for (int attempt = 0; ; attempt++)
            {
                ComExplorerState state = SnapshotExplorer(explorer);
                if (SameId(asked, state.CurrentFolderEntryId))
                {
                    error = null;
                    return state;
                }

                if (attempt == ExplorerFolderSettleAttempts)
                {
                    error = string.IsNullOrEmpty(state.CurrentFolderPath)
                        ? "Outlook does not say which folder its window shows"
                        : "Outlook's window shows '" + state.CurrentFolderPath + "'";
                    return null;
                }

                PumpedStaRunner.PumpedWait(ExplorerFolderSettleDelayMs);
            }
        }

        /// <summary>
        /// For goto_folder: shows a folder in Outlook's main window, or the store's Inbox when no folder is given, or
        /// its top folder when it has no Inbox. Opens a window when there is none. Returns the window's state once it
        /// shows the folder (<see cref="ShowFolder"/>).
        /// </summary>
        public ComExplorerState? TryGotoFolder(string? folderEntryId, string? storeEntryId, out string? error)
        {
            EnsureNotDisposed();
            if (string.IsNullOrWhiteSpace(folderEntryId) && string.IsNullOrWhiteSpace(storeEntryId))
            {
                throw new ArgumentException("A folder or a store to navigate to is required.", nameof(folderEntryId));
            }

            return ShowInMainWindow(folderEntryId, storeEntryId, search: null, out error);
        }

        /// <summary>
        /// For show_search_results: shows a folder or store first when one is given, then runs the query in Outlook's
        /// own search box. Outlook fills the results in later, so the state returned says nothing of them. A scope that
        /// Outlook does not support comes back as an error.
        /// </summary>
        public ComExplorerState? TryShowSearchResults(
            string query,
            int olSearchScope,
            string? folderEntryId,
            string? storeEntryId,
            out string? error)
        {
            EnsureNotDisposed();
            if (string.IsNullOrWhiteSpace(query))
            {
                throw new ArgumentException("Query must not be blank.", nameof(query));
            }

            return ShowInMainWindow(folderEntryId, storeEntryId, explorer => ((dynamic)explorer).Search(query, olSearchScope), out error);
        }

        /// <summary>
        /// What goto_folder and show_search_results do in Outlook's main window: shows the folder or the store when one
        /// is given, and then runs <paramref name="search"/> when there is one. Opens a window when there is none.
        /// Returns the window's state, or null with the reason.
        /// </summary>
        private ComExplorerState? ShowInMainWindow(string? folderEntryId, string? storeEntryId, Action<object>? search, out string? error)
        {
            string? capturedError = null;
            ComExplorerState? result = _runner.Run<ComExplorerState?>(() =>
            {
                object? folder = null;
                object? explorer = null;
                try
                {
                    if (folderEntryId != null || storeEntryId != null)
                    {
                        folder = ResolveNavigationFolder(folderEntryId, storeEntryId, out string? folderError);
                        if (folder == null)
                        {
                            capturedError = folderError;
                            return null;
                        }
                    }

                    explorer = EnsureVisibleExplorer(folder, out string? explorerError);
                    if (explorer == null)
                    {
                        capturedError = explorerError;
                        return null;
                    }

                    // Wait until the window shows the folder: a search of one folder covers the folder that is shown.
                    ComExplorerState? shown = folder == null ? null : ShowFolder(explorer, folder, out capturedError);
                    if (search == null || capturedError != null)
                    {
                        return shown;
                    }

                    search(explorer);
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
                    Release(folder);
                }
            });

            error = capturedError;
            return result;
        }

        /// <summary>
        /// The folder for <see cref="TryGotoFolder"/> and <see cref="TryShowSearchResults"/>: the one asked for, else
        /// the store's Inbox, else its top folder. <see cref="SpecialFolders.Resolve"/> finds the Inbox without making
        /// one. The caller releases it; null with a reason when there is none. Runs on the STA thread.
        /// </summary>
        private object? ResolveNavigationFolder(string? folderEntryId, string? storeEntryId, out string? error)
        {
            if (!string.IsNullOrEmpty(folderEntryId))
            {
                object? byId = OpenFolderByEntryId(_namespace!, folderEntryId!, storeEntryId);
                error = byId == null ? "FolderNotFound" : null;
                return byId;
            }

            error = null;
            dynamic? store = null;
            try
            {
                store = ((dynamic)_namespace!).GetStoreFromID(storeEntryId);
            }
            catch (Exception ex) when (IsComCallFailure(ex))
            {
                store = null;
            }

            if (store == null)
            {
                error = "StoreNotFound";
                return null;
            }

            try
            {
                string? storeId = TryGetString(() => (string?)store.StoreID);
                ComSpecialFolderStore special = new ComSpecialFolderStore((object)store, _namespace!, storeId);
                if (SpecialFolders.Resolve(special, SpecialFolders.OlFolderInbox, out object? inbox, out _)
                    == DefaultFolderResolution.Resolved)
                {
                    return inbox;
                }

                // Some shared mailboxes and data files have no Inbox.
                try
                {
                    return store.GetRootFolder();
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    error = "RootFolderUnavailable";
                    return null;
                }
            }
            finally
            {
                Release(store);
            }
        }

        /// <summary>
        /// The top folder of the store that <paramref name="folder"/> is in; null when it does not read. Runs on the
        /// STA thread.
        /// </summary>
        private static object? TryGetStoreRootFolder(object folder)
        {
            object? store = null;
            try
            {
                store = ((dynamic)folder).Store;
                return ((dynamic)store!).GetRootFolder();
            }
            catch (Exception ex) when (IsComCallFailure(ex))
            {
                return null;
            }
            finally
            {
                Release(store);
            }
        }

        /// <summary>
        /// Outlook's active main window, restored when minimized, brought to the front and onto a monitor
        /// (<see cref="OpenedWindows"/>). Without one it opens a window on <paramref name="preferredFolder"/>, or on
        /// the Inbox. The caller releases it; null with a reason when there is none. Runs on the STA thread.
        /// </summary>
        private object? EnsureVisibleExplorer(object? preferredFolder, out string? error)
        {
            error = null;
            dynamic app = _application!;
            object? explorer = null;
            try
            {
                explorer = app.ActiveExplorer();
            }
            catch (Exception ex) when (IsComCallFailure(ex))
            {
            }

            // ActiveExplorer can return a pin. Showing that would make it the person's window, and closing the window
            // would then end the pin. The pin can belong to another session, in this process or in another, so both are
            // asked.
            if (explorer != null && (ComposeSurface.IsPin(explorer) || IsRecordedPin(explorer)))
            {
                Release(explorer);
                explorer = null;
            }

            if (explorer == null)
            {
                object? defaultFolder = null;
                object? explorers = null;
                try
                {
                    object? folderToShow = preferredFolder;
                    if (folderToShow == null)
                    {
                        defaultFolder = ((dynamic)_namespace!).GetDefaultFolder(6);
                        folderToShow = defaultFolder;
                    }

                    explorers = app.Explorers;
                    object collection = explorers!;
                    object target = folderToShow!;

                    // Explorers.Add on the folder that the pin shows returns the pin itself (seen with Office LTSC
                    // 2024). AddShowMeExplorer then opens the window on another folder, and it is sent to the right one
                    // below.
                    explorer = ComposeSurface.AddShowMeExplorer(
                        f => ((dynamic)collection).Add(f, 0), // 0 = olFolderDisplayNormal
                        () => ComObjects.TryCount(() => app.Explorers) ?? -1,
                        target,
                        () => TryGetStoreRootFolder(target),
                        out bool rerouted,
                        out string? addError);
                    if (explorer == null)
                    {
                        error = addError;
                        return null;
                    }

                    object opened = explorer;
                    OpenedWindows.Open(() => ((dynamic)opened).Display());
                    if (rerouted)
                    {
                        ((dynamic)explorer!).CurrentFolder = target;
                    }
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                    error = DescribeComFailure(ex);
                    Release(explorer);
                    return null;
                }
                finally
                {
                    Release(explorers);
                    Release(defaultFolder);
                }
            }

            dynamic e = explorer!;
            OpenedWindows.Raise(() =>
            {
                ComposeSurface.ShowAgainWhereItStood(NativeWindows.WindowOf(explorer));

                try
                {
                    e.Activate();
                }
                catch (Exception ex) when (IsComCallFailure(ex))
                {
                }
            });

            return explorer;
        }

        /// <summary>
        /// Whether this Explorer is the pin that the registry has for this Outlook. Any OutlookAI process can have made
        /// it, and <see cref="ComposeSurface.IsPin"/> knows only those of this process. After a person closed the last
        /// window, <c>ActiveExplorer()</c> has returned the hidden pin. Reads without the registry's lock, so that
        /// showing a folder never waits for it.
        /// </summary>
        private bool IsRecordedPin(object explorer)
        {
            if (!(_outlookStamp is ProcessStamp outlook))
            {
                return false;
            }

            long recorded = _registry.TryRead()?.Find(outlook)?.PinWindow ?? 0;
            return recorded != 0 && ComposeSurface.TryGetWindowHandle(explorer) == recorded;
        }

        /// <summary>The window's title, folder and state. Runs on the STA thread.</summary>
        private static ComExplorerState SnapshotExplorer(object explorerObject)
        {
            dynamic explorer = explorerObject;
            string? caption = TryGetString(() => (string?)explorer.Caption);
            int? windowState = null;
            try
            {
                windowState = (int)explorer.WindowState;
            }
            catch (Exception ex) when (IsComCallFailure(ex))
            {
            }

            string? folderPath = null;
            string? folderName = null;
            string? folderEntryId = null;
            object? current = null;
            try
            {
                current = explorer.CurrentFolder;
                if (current != null)
                {
                    folderPath = TryGetString(() => (string?)((dynamic)current).FolderPath);
                    folderName = TryGetString(() => (string?)((dynamic)current).Name);
                    folderEntryId = TryReadFolderEntryId(current);
                }
            }
            catch (Exception ex) when (IsComCallFailure(ex))
            {
            }
            finally
            {
                Release(current);
            }

            return new ComExplorerState(caption, folderPath, folderName, windowState, folderEntryId);
        }
    }
}
