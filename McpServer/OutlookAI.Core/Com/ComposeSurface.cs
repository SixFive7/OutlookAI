// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// How a draft is written in an Outlook that shows no window, without the user seeing one. Measured on Office LTSC 2021
    /// and 2024 (Docs/live-tier-on-the-vm.md, sections 4.6 and 4.22; the numbers are in Docs/research/q149-draft-text/).
    /// <para>
    /// <c>Inspector.WordEditor</c> throws in an Outlook that shows no window and has not loaded Word; it does not return
    /// null. It is not about the draft's own window: once any window was shown, or one was activated, every later inspector
    /// gives its editor without being shown.
    /// </para>
    /// <para>
    /// <list type="number">
    /// <item><description><b>The pin</b> (<see cref="TryPinProcess"/>). An Outlook without a window ends when its only
    /// inspector is closed, and that took the compose path's own Outlook with it. An Explorer that is never displayed keeps
    /// it up, and the user can still open a normal window beside it. It does nothing for the editor.</description></item>
    /// <item><description><b>Word loaded with nothing shown</b> (<see cref="LoadWordUnseen"/>). Outlook's "Message" form
    /// page loads Word without a window and without the keyboard. Once per Outlook process, on the first
    /// draft.</description></item>
    /// <item><description><b>The promotion</b> (<see cref="PromoteForWordEditor(object, out string)"/>), when the page
    /// gives no editor or a direct read is refused: the draft's hidden window is activated and hidden again. It shows for
    /// 130 to 646 ms at most, and Outlook gets the keyboard meanwhile. The window is never moved: Outlook opens the next
    /// mail in it, where it stands.</description></item>
    /// </list>
    /// </para>
    /// <para>
    /// Every other draft reads its editor from an inspector that is never shown (<see cref="ObtainWordEditor"/>). Such an
    /// edit is kept only when the open mail is changed before <c>Close(olSave)</c> (<see cref="DraftEdit.MarkChanged"/>).
    /// That Word is loaded is recorded per Outlook process in <see cref="OutlookSessionRegistry"/>, and the first draft is
    /// made under its lock, so that two sessions do not both promote.
    /// </para>
    /// <para>
    /// The form page (<c>Inspector.ModifiedFormPages</c>) may never be in a mail that is kept. It stays in the saved draft
    /// as a custom form (<c>PidLidFormStorage</c>, <c>PidLidCustomFlag</c>), and Outlook sends such a mail as plain text
    /// with a winmail.dat: the HTML, the links and the pictures are gone for every reader but Outlook, and nothing set on
    /// the draft afterwards undoes it. So <see cref="LoadWordUnseen"/> alone names the pages, and it closes what it opened
    /// without saving (<c>T1/DraftEditTests</c>, <c>T2/LiveDraftOnTheWireTests</c>).
    /// </para>
    /// <para>
    /// A window the user could already see is never touched (<see cref="SelectWindowsToHide"/>).
    /// </para>
    /// </summary>
    public static class ComposeSurface
    {
        /// <summary>
        /// The IUnknown pointers of the pins this process holds. Nothing else tells a pin from another Explorer: it has no
        /// folder, caption or title of its own.
        /// </summary>
        private static readonly HashSet<IntPtr> PinPointers = new HashSet<IntPtr>();

        private static readonly object PinLock = new object();

        /// <summary>A top-level window, as far as <see cref="SelectWindowsToHide"/> needs it.</summary>
        public sealed class WindowState
        {
            public WindowState(IntPtr handle, bool visible)
            {
                Handle = handle;
                Visible = visible;
            }

            public IntPtr Handle { get; }

            /// <summary>
            /// Win32 <c>IsWindowVisible</c>. It is true for a minimized window too, so it says whether the user may have
            /// this window.
            /// </summary>
            public bool Visible { get; }
        }


        /// <summary>Whether <paramref name="explorer"/> is one of this process's pins.</summary>
        public static bool IsPin(object? explorer)
        {
            if (explorer == null)
            {
                return false;
            }

            IntPtr p = ComObjects.IdentityOf(explorer);
            if (p == IntPtr.Zero)
            {
                return false;
            }

            lock (PinLock)
            {
                return PinPointers.Contains(p);
            }
        }

        private static void RememberPin(object explorer, bool remember)
        {
            IntPtr p = ComObjects.IdentityOf(explorer);
            if (p == IntPtr.Zero)
            {
                return;
            }

            lock (PinLock)
            {
                if (remember)
                {
                    _ = PinPointers.Add(p);
                }
                else
                {
                    _ = PinPointers.Remove(p);
                }
            }
        }

        /// <summary>Takes <paramref name="explorer"/> out of the list of pins.</summary>
        public static void ForgetPin(object? explorer)
        {
            if (explorer != null)
            {
                RememberPin(explorer, remember: false);
            }
        }

        /// <summary>
        /// The windows to hide after a promotion: of those visible now and not before, the draft's own. Anything else that
        /// came up in that moment is the user's or Outlook's, such as a mail the user opened. Where Outlook would not name
        /// the draft's window, all that came up. None when the windows before are not known.
        /// </summary>
        /// <param name="before">The windows as the promotion found them; null when Windows would not say.</param>
        /// <param name="after">The windows now.</param>
        /// <param name="draftWindow">The draft's own window; zero when Outlook would not name it.</param>
        public static IReadOnlyList<IntPtr> SelectWindowsToHide(
            IEnumerable<WindowState>? before,
            IEnumerable<WindowState>? after,
            IntPtr draftWindow)
        {
            if (before == null || after == null)
            {
                return Array.Empty<IntPtr>();
            }

            HashSet<IntPtr> visibleBefore = new HashSet<IntPtr>(before.Where(w => w.Visible).Select(w => w.Handle));
            List<WindowState> now = after.ToList();
            bool named = draftWindow != IntPtr.Zero && now.Any(w => w.Handle == draftWindow);
            return now
                .Where(w => w.Visible && !visibleBefore.Contains(w.Handle) && (!named || w.Handle == draftWindow))
                .Select(w => w.Handle)
                .ToList();
        }

        /// <summary>
        /// Activates <paramref name="inspectorObject"/>, hides its window again and returns its Word document. Null when
        /// that did not work: the caller then refuses or reports, and never writes a lesser draft without saying so.
        /// </summary>
        internal static object? PromoteForWordEditor(object inspectorObject, out string? error)
        {
            return PromoteForWordEditor(inspectorObject, out error, out _);
        }

        /// <summary>
        /// The same, and says whether Outlook showed no window when it began, which the audit line reports in
        /// <c>composeSurface</c>. <paramref name="error"/> is <see cref="ComErrorTokens.NoWordEditor"/> or
        /// <see cref="ComErrorTokens.ActivateFailed"/>, with the cause after the colon.
        /// </summary>
        internal static object? PromoteForWordEditor(object inspectorObject, out string? error, out bool outlookWasWindowless)
        {
            error = null;
            outlookWasWindowless = false;
            if (inspectorObject == null)
            {
                error = "NoInspector";
                return null;
            }

            IReadOnlyList<WindowState>? before = null;
            try
            {
                before = SnapshotOutlookWindows();
                outlookWasWindowless = !before.Any(w => w.Visible);
            }
            catch (Exception)
            {
                // The promotion goes on. Its window then shows until the compose closes it, because hiding needs to know
                // what showed before.
            }

            try
            {
                ((dynamic)inspectorObject).Activate();
            }
            catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
            {
                error = ComErrorTokens.With(ComErrorTokens.ActivateFailed, OutlookComSession.DescribeComFailure(ex));
            }

            // Asked of the inspector this compose holds, so that no further one is opened.
            IntPtr draftWindow = NativeWindows.WindowOf(inspectorObject);
            HideTheDraftsWindow(before, draftWindow);

            // Outlook can show the window again after its own layout, so it is hidden a second time after a moment.
            PumpedStaRunner.PumpedWait(60);
            HideTheDraftsWindow(before, draftWindow);

            // Outlook may have shown the window at a place on no monitor that it kept from an earlier one: Office LTSC 2024
            // corrects such a place, and for 2021 that was not measured. Hidden there, it would take the next mail the
            // person opens. So it comes back now.
            _ = OpenedWindows.BringBackStranded();

            // For as long as a direct read: an Outlook at work can refuse once and give the editor a moment later.
            object? document = ReadEditorDirectly(inspectorObject, out string? refusal);
            error ??= document == null ? refusal : null;
            return document;
        }

        /// <summary>
        /// Hides again what the promotion put on screen, where it stands. Outlook's own thread does it, as when Outlook
        /// hides a window itself, so the window beside it gets the keyboard back. Hidden from here it would stay the active
        /// window with nobody seeing it, and what is typed in Outlook would go nowhere (Docs/live-tier-on-the-vm.md,
        /// section 4.27).
        /// </summary>
        private static void HideTheDraftsWindow(IReadOnlyList<WindowState>? before, IntPtr draftWindow)
        {
            try
            {
                IReadOnlyList<WindowState> after = SnapshotOutlookWindows();
                foreach (IntPtr h in SelectWindowsToHide(before, after, draftWindow))
                {
                    _ = NativeWindows.ShowWindowAsync(h, NativeWindows.SW_HIDE);
                }
            }
            catch (Exception)
            {
            }
        }

        /// <summary>
        /// Makes the Explorer that is never displayed and keeps an Outlook without a window up when an inspector closes.
        /// Null when Outlook has one already. The session releases the object; the last session to leave closes the window.
        /// </summary>
        internal static object? TryPinProcess(object applicationObject, object namespaceObject, out string? error)
        {
            error = null;
            object? explorers = null;
            object? folder = null;
            try
            {
                explorers = ((dynamic)applicationObject).Explorers;
                int count = (int)((dynamic)explorers!).Count;
                if (count > 0)
                {
                    // The user's own window, or another session's pin. Only the last session to leave closes a pin, and
                    // this session counts, so relying on that one is safe.
                    return null;
                }

                folder = ((dynamic)namespaceObject).GetDefaultFolder(6); // olFolderInbox

                // 0 is olFolderDisplayNormal. Never followed by Display(): without it the window stays invisible.
                object created = ((dynamic)explorers!).Add(folder, 0);
                RememberPin(created, remember: true);
                return created;
            }
            catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
            {
                error = OutlookComSession.DescribeComFailure(ex);
                return null;
            }
            finally
            {
                OutlookComSession.Release(folder);
                OutlookComSession.Release(explorers);
            }
        }

        /// <summary>
        /// Adds the Explorer that a tool shows to the user, and never returns one that was there already.
        /// <para>
        /// On Office LTSC 2024 <c>Explorers.Add</c> returns an Explorer that is not displayed when that one shows the same
        /// folder; on any other folder it makes a new one. The pin stands on the default Inbox. Showing it to the user
        /// would mean that their closing it ends Outlook.
        /// </para>
        /// <para>
        /// So an Explorer that is a pin, or that came without the count going up, is released, and one is added on
        /// <paramref name="alternateFolder"/>; <paramref name="rerouted"/> tells the caller to take it to
        /// <paramref name="folder"/> once it is on screen. The count is looked at too, because a pin that another session
        /// made has another pointer here.
        /// </para>
        /// </summary>
        /// <param name="add"><c>Explorers.Add(folder, olFolderDisplayNormal)</c>.</param>
        /// <param name="countExplorers">A fresh <c>Explorers.Count</c>; negative when it cannot be read.</param>
        /// <param name="folder">The folder the caller wants on screen.</param>
        /// <param name="alternateFolder">
        /// Another folder to open the window on, the store's top folder. Called at most once; released here.
        /// </param>
        /// <param name="rerouted">Whether the returned Explorer was added on the alternate folder.</param>
        /// <param name="error">Why nothing was returned.</param>
        internal static object? AddShowMeExplorer(
            Func<object, object?> add,
            Func<int> countExplorers,
            object folder,
            Func<object?> alternateFolder,
            out bool rerouted,
            out string? error)
        {
            rerouted = false;
            error = null;
            int before = countExplorers();
            object? explorer = add(folder);
            if (!IsExistingExplorer(explorer, before, countExplorers))
            {
                return explorer;
            }

            OutlookComSession.Release(explorer);
            object? alternate = null;
            try
            {
                alternate = alternateFolder();
                if (alternate == null)
                {
                    error = "Outlook handed back an Explorer that already existed - its hidden lifetime window - for this folder, "
                        + "and no other folder was available to open a new window on.";
                    return null;
                }

                before = countExplorers();
                explorer = add(alternate);
                if (IsExistingExplorer(explorer, before, countExplorers))
                {
                    OutlookComSession.Release(explorer);
                    error = "Outlook handed back an Explorer that already existed for every folder tried, so no window was opened.";
                    return null;
                }

                rerouted = true;
                return explorer;
            }
            finally
            {
                OutlookComSession.Release(alternate);
            }
        }

        /// <summary>
        /// Whether <c>Explorers.Add</c> gave an Explorer that was there already: a pin, or the count did not go up.
        /// </summary>
        private static bool IsExistingExplorer(object? explorer, int countBefore, Func<int> countExplorers)
        {
            if (explorer == null || IsPin(explorer))
            {
                return true;
            }

            if (countBefore < 0)
            {
                return false;
            }

            int after = countExplorers();
            return after >= 0 && after <= countBefore;
        }

        /// <summary><c>Inspector.Close</c>'s olSave.</summary>
        internal const int OlSave = 0;

        /// <summary><c>Inspector.Close</c>'s olDiscard.</summary>
        internal const int OlDiscard = 1;

        /// <summary>
        /// How long a direct read of the editor is tried again before it counts as refused. Every one of 220 measured reads
        /// answered at once.
        /// </summary>
        internal const int DirectReadBudgetMilliseconds = 2_000;

        private const int DirectReadIntervalMilliseconds = 250;

        /// <summary>
        /// Has an Outlook that shows no window load Word with nothing shown, when it has not yet: after that a draft's
        /// editor is read directly (<see cref="ObtainWordEditor"/>). The page is put on the inspector of
        /// <paramref name="openDraft"/>, a stored draft opened by its id, which is closed without saving; the caller opens
        /// the draft again for its text. Of 1,005 drafts all gave the editor and stayed as they were
        /// (Docs/live-tier-on-the-vm.md, section 4.22). Under the registry's lock, so that sessions drafting at once load
        /// Word once. True when the draft was opened for it, whatever came of it; without an editor the promotion follows.
        /// </summary>
        internal static bool LoadWordUnseen(DraftEditorGate gate, Func<object?> openDraft)
        {
            if (!(gate?.Outlook is ProcessStamp outlook) || OutlookShowsAWindow())
            {
                return false;
            }

            return gate.Registry.Update(
                state =>
                {
                    RegisteredOutlook? record = state.Find(outlook);
                    if (record != null && (record.PromotedUtcTicks != 0 || record.DirectRefused))
                    {
                        return false;
                    }

                    if (ThePageGivesAnEditor(openDraft))
                    {
                        SessionRegistryRules.EditorOutcome(state, outlook, DraftEditorRoute.Promote, editorObtained: true, DateTime.UtcNow.Ticks);
                    }

                    return true;
                },
                out _);
        }

        private static bool ThePageGivesAnEditor(Func<object?> openDraft)
        {
            object? draft = null;
            object? inspector = null;
            object? document = null;
            try
            {
                draft = openDraft();
                inspector = ((dynamic)draft!).GetInspector;
                AddTheMessagePage(inspector!);
                document = ReadEditorDirectly(inspector!, out _);
                return document != null;
            }
            catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
            {
                return false;
            }
            finally
            {
                // Never saved: the stored draft must not get the page.
                CloseUnsaved(inspector);
                OutlookComSession.Release(document);
                OutlookComSession.Release(inspector);
                OutlookComSession.Release(draft);
            }
        }

        /// <summary>
        /// Closes a compose window, if there is one, without saving. An Outlook that refuses keeps it open.
        /// </summary>
        internal static void CloseUnsaved(object? inspector)
        {
            if (inspector == null)
            {
                return;
            }

            try
            {
                ((dynamic)inspector).Close(OlDiscard);
            }
            catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
            {
            }
        }

        private static void AddTheMessagePage(object inspector)
        {
            object? pages = null;
            object? page = null;
            try
            {
                pages = ((dynamic)inspector).ModifiedFormPages;
                page = ((dynamic)pages!).Add("Message");
            }
            finally
            {
                OutlookComSession.Release(page);
                OutlookComSession.Release(pages);
            }
        }

        /// <summary>
        /// The draft's Word editor, by the route that <see cref="SessionRegistryRules.DecideEditorRoute"/> picks: directly,
        /// or through the one promotion of this Outlook process. Decision, promotion and record are made under the
        /// registry's lock, so that a second session drafting at the same moment waits and then reads directly. Null with
        /// <paramref name="error"/> (<see cref="ComErrorTokens.NoWordEditor"/> or
        /// <see cref="ComErrorTokens.ActivateFailed"/>, with the failure).
        /// <para>
        /// <paramref name="route"/> decides how the edit is kept: <see cref="DraftEditorRoute.Direct"/> with
        /// <see cref="DraftEdit.MarkChanged"/> and <c>Close(olSave)</c>, <see cref="DraftEditorRoute.Promote"/> with
        /// <c>CurrentItem.Save()</c> and <c>Close(olDiscard)</c>. A direct read that is refused promotes the same
        /// inspector, and the route is then Promote.
        /// </para>
        /// </summary>
        internal static object? ObtainWordEditor(
            object inspectorObject,
            DraftEditorGate gate,
            out DraftEditorRoute route,
            out bool outlookWasWindowless,
            out string? error)
        {
            if (gate == null)
            {
                throw new ArgumentNullException(nameof(gate));
            }

            route = DraftEditorRoute.Promote;
            outlookWasWindowless = false;
            error = null;
            if (inspectorObject == null)
            {
                error = "NoInspector";
                return null;
            }

            // Outlook opens the next mail where this window stands when it closes, so it has to be on a monitor first.
            _ = OpenedWindows.BringBackStranded();
            object? document = null;
            string? promoteError = null;
            bool windowless = false;
            DraftEditorRoute decided;
            if (gate.Outlook is ProcessStamp outlook)
            {
                decided = gate.Registry.Update(
                    state =>
                    {
                        // Read under the lock: another session's promotion shows its window for a moment, and holds this
                        // lock while it does.
                        bool showsWindow = OutlookShowsAWindow();
                        windowless = !showsWindow;
                        DraftEditorRoute chosen = SessionRegistryRules.DecideEditorRoute(showsWindow, state.Find(outlook));
                        if (chosen == DraftEditorRoute.Promote)
                        {
                            document = PromoteForWordEditor(inspectorObject, out promoteError, out windowless);
                            SessionRegistryRules.EditorOutcome(state, outlook, chosen, document != null, DateTime.UtcNow.Ticks);
                        }

                        return chosen;
                    },
                    out RegistryAccess access);
                gate.LastAccess = access;
            }
            else
            {
                // Outlook's process was not found at connect, so nothing can be recorded: an Outlook without a window is
                // promoted for every draft.
                bool showsWindow = OutlookShowsAWindow();
                windowless = !showsWindow;
                decided = showsWindow ? DraftEditorRoute.Direct : DraftEditorRoute.Promote;
                if (decided == DraftEditorRoute.Promote)
                {
                    document = PromoteForWordEditor(inspectorObject, out promoteError, out windowless);
                }
            }

            route = decided;
            outlookWasWindowless = windowless;
            gate.LastRoute = decided;
            if (decided == DraftEditorRoute.Promote)
            {
                error = document == null ? promoteError ?? ComErrorTokens.NoWordEditor : null;
                return document;
            }

            document = ReadEditorDirectly(inspectorObject, out string? refusal);
            if (document != null)
            {
                return document;
            }

            // Refused: the same draft is promoted, under the registry's lock.
            route = DraftEditorRoute.Promote;
            gate.LastRoute = route;
            if (gate.Outlook is ProcessStamp refusedIn)
            {
                document = gate.Registry.Update(
                    state =>
                    {
                        SessionRegistryRules.EditorOutcome(state, refusedIn, DraftEditorRoute.Direct, editorObtained: false, DateTime.UtcNow.Ticks);
                        object? promoted = PromoteForWordEditor(inspectorObject, out promoteError, out windowless);
                        SessionRegistryRules.EditorOutcome(state, refusedIn, DraftEditorRoute.Promote, promoted != null, DateTime.UtcNow.Ticks);
                        return promoted;
                    },
                    out _);
            }
            else
            {
                document = PromoteForWordEditor(inspectorObject, out promoteError, out windowless);
            }

            outlookWasWindowless = windowless;
            error = document == null ? promoteError ?? refusal ?? ComErrorTokens.NoWordEditor : null;
            return document;
        }

        /// <summary>
        /// Records that an edit made through a direct read was not kept (<see cref="DraftEdit.WasKept"/>): the next draft
        /// in this Outlook is promoted, and a promotion that works puts the direct read back in use.
        /// </summary>
        internal static void DirectEditNotKept(DraftEditorGate gate)
        {
            if (gate?.Outlook is ProcessStamp outlook)
            {
                _ = gate.Registry.Update(
                    state =>
                    {
                        SessionRegistryRules.EditorOutcome(state, outlook, DraftEditorRoute.Direct, editorObtained: false, DateTime.UtcNow.Ticks);
                        return 0;
                    },
                    out _);
            }
        }

        /// <summary>
        /// The editor of an inspector, tried for up to <see cref="DirectReadBudgetMilliseconds"/>. Nothing is shown,
        /// activated or added. An edit made through it is kept only when the open mail is changed before
        /// <c>Close(olSave)</c> (<see cref="DraftEdit.MarkChanged"/>). Null with the reason when the editor was refused.
        /// </summary>
        internal static object? ReadEditorDirectly(object inspectorObject, out string? error)
        {
            error = null;
            Stopwatch elapsed = Stopwatch.StartNew();
            string? failure = null;
            while (true)
            {
                try
                {
                    object? document = ((dynamic)inspectorObject).WordEditor;
                    if (document != null)
                    {
                        return document;
                    }

                    failure = "returned null";
                }
                catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                {
                    failure = OutlookComSession.DescribeComFailure(ex);
                }

                if (elapsed.ElapsedMilliseconds + DirectReadIntervalMilliseconds > DirectReadBudgetMilliseconds)
                {
                    error = ComErrorTokens.With(ComErrorTokens.NoWordEditor, failure);
                    return null;
                }

                PumpedStaRunner.PumpedWait(DirectReadIntervalMilliseconds);
            }
        }

        /// <summary>Whether Outlook has a window that a person could see; a minimized one counts.</summary>
        public static bool OutlookShowsAWindow()
        {
            try
            {
                return SnapshotOutlookWindows().Any(w => w.Visible);
            }
            catch (Exception ex) when (!(ex is OutOfMemoryException))
            {
                // Not knowing counts as no window, because the promotion works in both states.
                return false;
            }
        }

        /// <summary>
        /// The window of an Explorer or Inspector; 0 when Outlook will not say. The registry records a pin by it, and a pin
        /// that another process made is known by it.
        /// </summary>
        internal static long TryGetWindowHandle(object? outlookWindowObject)
        {
            return NativeWindows.WindowOf(outlookWindowObject).ToInt64();
        }

        /// <summary>
        /// Shows a minimized window again as it was before, maximized or not, which Outlook's own <c>WindowState</c> does
        /// not tell. Any other window stays as it is.
        /// </summary>
        internal static void ShowAgainWhereItStood(IntPtr window)
        {
            if (NativeWindows.IsIconic(window))
            {
                _ = NativeWindows.ShowWindow(window, NativeWindows.SW_RESTORE);
            }
        }

        /// <summary>
        /// Whether <paramref name="window"/> still exists, belongs to this Outlook and is not visible, as a pin's window
        /// is.
        /// </summary>
        internal static bool IsHiddenWindowOf(long window, int outlookPid)
        {
            if (window == 0 || outlookPid <= 0)
            {
                return false;
            }

            IntPtr handle = new IntPtr(window);
            if (!NativeWindows.IsWindow(handle))
            {
                return false;
            }

            _ = NativeWindows.GetWindowThreadProcessId(handle, out uint pid);
            return (int)pid == outlookPid && !NativeWindows.IsWindowVisible(handle);
        }

        /// <summary>
        /// Closes the pin with this window, and only while that is not visible: a window a person could see is theirs. True
        /// when it was closed or is gone; false, with the reason, when it was left.
        /// </summary>
        internal static bool TryClosePinByWindow(object applicationObject, long window, int outlookPid, out string? detail)
        {
            detail = null;
            if (window == 0)
            {
                return true;
            }

            IntPtr handle = new IntPtr(window);
            if (!NativeWindows.IsWindow(handle))
            {
                detail = "the pin's window no longer exists";
                return true;
            }

            if (NativeWindows.IsWindowVisible(handle))
            {
                detail = "the recorded window is visible - a person may be using it, so it is not closed";
                return false;
            }

            if (outlookPid > 0)
            {
                _ = NativeWindows.GetWindowThreadProcessId(handle, out uint pid);
                if ((int)pid != outlookPid)
                {
                    detail = "the recorded window belongs to another process";
                    return true;
                }
            }

            object? explorers = null;
            try
            {
                explorers = ((dynamic)applicationObject).Explorers;
                int count = (int)((dynamic)explorers!).Count;
                for (int i = count; i >= 1; i--)
                {
                    object? explorer = null;
                    try
                    {
                        explorer = ((dynamic)explorers!).Item(i);
                        if (TryGetWindowHandle(explorer) == window)
                        {
                            ((dynamic)explorer!).Close();
                            ForgetPin(explorer);
                            return true;
                        }
                    }
                    finally
                    {
                        OutlookComSession.Release(explorer);
                    }
                }

                detail = "no Explorer has the recorded window";
                return !NativeWindows.IsWindow(handle);
            }
            catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
            {
                detail = OutlookComSession.DescribeComFailure(ex);
                return false;
            }
            finally
            {
                OutlookComSession.Release(explorers);
            }
        }

        /// <summary>
        /// Every top-level window owned by the OUTLOOK.EXE processes. Throws when Windows did not list them all: half a list
        /// would call a window of the person's a new one.
        /// </summary>
        public static IReadOnlyList<WindowState> SnapshotOutlookWindows()
        {
            HashSet<int> pids = new HashSet<int>();
            foreach (Process p in OutlookProcesses.InThisSession())
            {
                try
                {
                    _ = pids.Add(p.Id);
                }
                finally
                {
                    p.Dispose();
                }
            }

            List<WindowState> windows = new List<WindowState>();
            if (pids.Count == 0)
            {
                return windows;
            }

            bool listedAll = NativeWindows.EnumWindows(
                (h, l) =>
                {
                    _ = NativeWindows.GetWindowThreadProcessId(h, out uint pid);
                    if (pids.Contains((int)pid))
                    {
                        windows.Add(new WindowState(h, NativeWindows.IsWindowVisible(h)));
                    }

                    return true;
                },
                IntPtr.Zero);

            return listedAll ? windows : throw new InvalidOperationException("Windows did not list every window.");
        }

        /// <summary>
        /// How many windows a person can see now: visible, not minimized, on a monitor, and no tooltip or its shadow
        /// (<see cref="NativeWindows.IsTooltipOrItsShadow"/>).
        /// </summary>
        public static int CountUserVisibleWindows() => UserVisibleWindowHandles().Count;

        /// <summary>
        /// The windows that <see cref="CountUserVisibleWindows"/> counts, for a test that has to name them.
        /// </summary>
        public static IReadOnlyList<IntPtr> UserVisibleWindowHandles()
        {
            List<IntPtr> handles = new List<IntPtr>();
            IReadOnlyList<MonitorArea> monitors = WindowPlaces.Monitors();
            foreach (WindowState w in SnapshotOutlookWindows())
            {
                if (!w.Visible)
                {
                    continue;
                }

                if (!NativeWindows.GetWindowRect(w.Handle, out NativeWindows.RECT r))
                {
                    continue;
                }

                if (r.Right <= r.Left || r.Bottom <= r.Top)
                {
                    continue;
                }

                if (NativeWindows.IsIconic(w.Handle) || (monitors.Count > 0 && WindowPlaces.MonitorOf(r, monitors) == null))
                {
                    continue;
                }

                if (NativeWindows.IsTooltipOrItsShadow(NativeWindows.ClassNameOf(w.Handle)))
                {
                    continue;
                }

                handles.Add(w.Handle);
            }

            return handles;
        }
    }

    /// <summary>
    /// What a compose needs to choose its way to the editor and to record what came of it: the user's registry and the
    /// Outlook it is in.
    /// </summary>
    internal sealed class DraftEditorGate
    {
        internal DraftEditorGate(OutlookSessionRegistry registry, ProcessStamp? outlook)
        {
            Registry = registry ?? throw new ArgumentNullException(nameof(registry));
            Outlook = outlook;
        }

        internal OutlookSessionRegistry Registry { get; }

        /// <summary>The Outlook the session is attached to; null when its process was not found.</summary>
        internal ProcessStamp? Outlook { get; }

        /// <summary>The route the last compose took, for diagnosis.</summary>
        internal DraftEditorRoute? LastRoute { get; set; }

        /// <summary>How the last change of the registry went, for diagnosis.</summary>
        internal RegistryAccess? LastAccess { get; set; }
    }
}
