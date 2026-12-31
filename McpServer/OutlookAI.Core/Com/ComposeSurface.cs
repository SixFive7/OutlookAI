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
    /// THE INVISIBLE COMPOSE SURFACE (v3.MD D49, soak fix 22).
    /// <para>
    /// What it rests on, measured on Office LTSC 2021 (16.0.14334) by the D49 probe of 2026-07-31 - 22 runs on
    /// one machine, kept with their sample sizes in <c>Docs/research/q149-draft-text/</c>:
    /// <c>Inspector.WordEditor</c> is unobtainable while Outlook has no window that is displayed or was
    /// activated - it does not return null, it THROWS <c>COMException "The operation failed."</c> (2 of 2
    /// cold starts, and every such read D46 and D48 made). The window it needs is the PROCESS's, not the
    /// draft's own: once Outlook shows a window, a never-shown inspector hands out its editor directly
    /// (D45: 31 of 31), and after one activation in a process later never-activated inspectors got it too
    /// (the maintainer's audit log, 20 of 21). What CAN be controlled is whether a HUMAN ever sees the
    /// window. The same questions on Office LTSC 2024 (16.0.17932) were measured by the Q149 (d) suite
    /// (<c>T2/LiveQ149WindowlessComposeTests</c>) on 2026-11-17, with its results in that folder: the editor
    /// refused the same way (L2, 20 of 20 on the two test guests) - after 30 seconds of reads, and with a
    /// window shown by Windows, as well (W2-W5) - and after one promotion in a process the later
    /// never-activated inspectors handed it out (W6, 60 of 60), their edits not kept by
    /// <c>CurrentItem.Save()</c> (W6, 0 of 60). What does keep them is in <see cref="DraftEdit"/>.
    /// </para>
    /// <para>
    /// So this class does three things: the first is about Outlook's life, the other two are the two ways to an editor.
    /// </para>
    /// <list type="number">
    /// <item><description>
    /// <b>The process pin</b> (<see cref="TryPinProcess"/>) - a NON-DISPLAYED
    /// <c>Explorers.Add(folder, 0)</c>. It does nothing whatsoever for the editor, but it
    /// is a complete cure for the LIFETIME problem: measured on Office LTSC 2021 (2 of 2 cold
    /// starts) and on Office LTSC 2024 (Q149 L1: 40 of 40 shipped composes without the pin, 0 of 10
    /// with it), a window-less Outlook EXITS when the only Inspector is closed, which is what killed the compose path's own
    /// instance, made <c>update_draft</c> fail with <c>com_failure</c>, and produced the
    /// three <c>RPC_S_SERVER_UNAVAILABLE</c> suite failures. With a non-displayed Explorer
    /// held the instance survives, and D33 promotability is preserved (probe-measured:
    /// launching outlook.exe with the pin held still gives the user a normal window).
    /// </description></item>
    /// <item><description>
    /// <b>Word loaded with nothing shown</b> (<see cref="LoadWordUnseen"/>, 2026-12-28, question 223). What an Outlook that
    /// shows no window lacks is Word, and Outlook's "Message" form page loads it without showing a window or taking the
    /// keyboard. The page may never be in a mail that is kept (below), so the first draft is opened once for it, closed
    /// without saving, and opened again for its text. Once per Outlook process.
    /// </description></item>
    /// <item><description>
    /// <b>The editor promotion</b> (<see cref="PromoteForWordEditor"/>), for when the page gives no editor or a direct read
    /// is refused - <c>Activate()</c> the inspector,
    /// whose window exists already and is hidden, then have that one window hidden again.
    /// Measured on Office LTSC 2021 (2 runs): 53-79 ms from the <c>Activate()</c> to a live WordEditor -
    /// the activation itself took 314-611 ms - with the window ending <c>IsWindowVisible == false</c>: absent
    /// from the screen, the taskbar and Alt-Tab.
    /// <para>
    /// The window shows for a moment, where Outlook has it: on Office LTSC 2024 in 50 of 50 composes on the two
    /// test guests at (25,25), 768x519, for 130-646 ms, and Outlook got the foreground (Q149, 2026-11-17).
    /// </para>
    /// <para>
    /// IT MOVES NO WINDOW (2026-12-21). Until then it first moved every hidden window of Outlook to
    /// (-32000,-32000), so that the activated one would show where nobody sees it, and moved none back. Outlook
    /// keeps the windows of closed mails and opens the next mail in one, where it stands, so the draft just made
    /// opened off every monitor, in the taskbar and nowhere else - the maintainer's report, and what
    /// <see cref="OpenedWindows"/> undoes for windows an older version left there. And the move did not do what it
    /// was for: a window-less Outlook LTSC 2024 showed the window at (25,25) all the same.
    /// </para>
    /// </description></item>
    /// </list>
    /// <para>
    /// <b>Since 2026-11-18 (Q208 B) this happens once per Outlook process, not once per draft</b>
    /// (<see cref="ObtainWordEditor"/>). Every later draft in that process, and every draft while Outlook shows a
    /// window a person could see, reads its editor straight from an inspector that is never activated, and keeps
    /// the edit by changing the open mail before <c>Close(olSave)</c> (<see cref="DraftEdit.MarkChanged"/>). A read
    /// that is refused is followed by the promotion of that same draft. The per-user
    /// <see cref="OutlookSessionRegistry"/> records the promotion, so it holds across every OutlookAI process of
    /// the user, and the decision and the promotion are made under its lock, so two sessions drafting at once do
    /// not both promote. The pin is made when the first draft needs it (Q175 (b)), not at connect, is shared by
    /// every session, and the last session out closes it (Q118 (a)).
    /// </para>
    /// <para>
    /// ⚠ <b>NO FORM PAGE IN A MAIL THAT IS KEPT</b> (2026-12-28). From 2026-11-18 until then this class wrote the draft in an
    /// inspector with Outlook's "Message" page (<c>Inspector.ModifiedFormPages</c>), which also makes <c>Close(olSave)</c> keep the edit. The
    /// page stays in the saved draft as a custom form (<c>PidLidFormStorage</c>, <c>PidLidCustomFlag</c>), and Outlook sends
    /// such a mail as plain text with a winmail.dat: 72 of 72 read as they left, with the HTML, the links and the signature's
    /// picture gone for every reader but Outlook. Nothing set on the draft afterwards undid it. Without the page 21 of
    /// 21 left as normal mail (<c>T2/LiveDraftOnTheWireTests</c>). So <see cref="LoadWordUnseen"/> alone names the pages, and it
    /// closes what it opened without saving (<c>T1/DraftEditTests</c>).
    /// </para>
    /// <para>
    /// SAFETY RULE, and the reason the window selection is a pure function
    /// (<see cref="SelectWindowsToHide"/>): a window the user could already see is NEVER touched.
    /// Promotion hides only the draft's own window, and only when it became visible
    /// DURING the promotion. A minimized or DWM-cloaked Outlook still reports
    /// <c>IsWindowVisible == true</c>, so the user's own minimized Outlook can never be
    /// selected - nor can a mail the user opens while the promotion runs.
    /// </para>
    /// </summary>
    public static class ComposeSurface
    {
        /// <summary>
        /// IUnknown pointers of every lifetime pin this PROCESS holds. COM identity is the
        /// only sound way to recognise a pin: it has no distinguishing folder, caption or
        /// window title, and several server sessions can be live at once, so per-session
        /// ownership is not enough to answer "is this Explorer a pin?".
        /// </summary>
        private static readonly HashSet<IntPtr> PinPointers = new HashSet<IntPtr>();

        private static readonly object PinLock = new object();

        /// <summary>
        /// One top-level window, reduced to what the selection rules need. A record so the
        /// rules can be exercised in T1 without a window manager.
        /// </summary>
        public sealed class WindowState
        {
            public WindowState(IntPtr handle, bool visible)
            {
                Handle = handle;
                Visible = visible;
            }

            public IntPtr Handle { get; }

            /// <summary>
            /// Win32 <c>IsWindowVisible</c>. NOTE: this is TRUE for a minimized window and
            /// TRUE for a DWM-cloaked one - which is exactly why it is the right predicate
            /// for "the user might be able to see this", and why nothing here uses a
            /// rectangle test to decide ownership.
            /// </summary>
            public bool Visible { get; }
        }


        /// <summary>True when <paramref name="explorer"/> IS one of this process's pins.</summary>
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

        /// <summary>Drops <paramref name="explorer"/> from the pin registry (teardown).</summary>
        public static void ForgetPin(object? explorer)
        {
            if (explorer != null)
            {
                RememberPin(explorer, remember: false);
            }
        }

        /// <summary>
        /// Windows to hide AFTER promoting: of those visible now that were not visible before, the draft's own.
        /// Every promotion ever recorded showed one window (80 of 80, Q149); anything else that came up in that
        /// moment is not the promotion's - a mail the user opened, a question Outlook asks. Where Outlook would not
        /// name the draft's window, or named none of its top-level ones, all of the difference, a window the
        /// promotion CREATED among it. A window the user already had open is never returned, and nothing is when the
        /// windows before are not known.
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
        /// Promotes <paramref name="inspectorObject"/> so its <c>WordEditor</c> becomes
        /// obtainable, and hides its window again. Returns the Word
        /// document, or null when the surface could not be promoted (the CALLER must then
        /// refuse or report - never silently compose a lesser draft, D49).
        /// </summary>
        internal static object? PromoteForWordEditor(object inspectorObject, out string? error)
        {
            return PromoteForWordEditor(inspectorObject, out error, out _);
        }

        /// <summary>
        /// <see cref="PromoteForWordEditor(object, out string)"/>, also saying whether Outlook had no window a
        /// person could see when the promotion began - the case the promotion exists for, and the one the
        /// audit line's <c>composeSurface</c> reports as <c>wordEditorPromoted</c>. Since 2026-11-18 (Q208 B) a
        /// compose promotes only where Outlook shows no window, or after a direct read of its editor was refused,
        /// which can happen while Outlook shows one; this is what tells the two apart.
        /// <para>
        /// A refusal keeps its cause: <paramref name="error"/> is <see cref="ComErrorTokens.NoWordEditor"/>
        /// or <see cref="ComErrorTokens.ActivateFailed"/> with the failure's type and HRESULT after the colon
        /// (<see cref="ComErrorTokens.With"/>), where it used to be the bare word.
        /// </para>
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
                // Window discipline is best-effort; a failure here must not stop the promotion. The draft's
                // window then shows until the compose closes it: hiding needs to know what showed before.
            }

            try
            {
                ((dynamic)inspectorObject).Activate();
            }
            catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
            {
                error = ComErrorTokens.With(ComErrorTokens.ActivateFailed, OutlookComSession.DescribeComFailure(ex));
            }

            // The window the activation showed, asked of the inspector this compose holds - no further one is taken.
            IntPtr draftWindow = NativeWindows.WindowOf(inspectorObject);
            HideTheDraftsWindow(before, draftWindow);

            // Outlook can re-show the promoted window once its own layout pass
            // runs; one pumped settle plus a second sweep covers that without a race.
            PumpedStaRunner.PumpedWait(60);
            HideTheDraftsWindow(before, draftWindow);

            // Outlook may have shown the window on no monitor, at a place it kept from an older version's parking: Office
            // LTSC 2024 corrects such a place, and whether 2021 does was not measured. Hidden there, it would take the next
            // mail the person opens, and closing the draft would make Outlook keep that place again; so it comes back now.
            _ = OpenedWindows.BringBackStranded();

            // Asked again for as long as a direct read is: an Outlook at work refused it once, and the agent was told to
            // retry in a moment.
            object? document = ReadEditorDirectly(inspectorObject, out string? refusal);
            error ??= document == null ? refusal : null;
            return document;
        }

        /// <summary>
        /// Hides again what the promotion put on screen, where it stands. Safe to call repeatedly.
        /// Outlook's own thread does it, as when Outlook hides a window itself, so the window beside it is the active one
        /// again and has the keyboard. Until 2026-12-31 it was hidden from here and stayed the active one with nobody seeing
        /// it, so keys typed in Outlook's main window went nowhere (runbook section 4.27).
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
                // Best-effort by construction.
            }
        }

        /// <summary>
        /// Creates the non-displayed Explorer that keeps a window-less Outlook alive across
        /// an <c>Inspector.Close</c>. Returns the Explorer RCW (the SESSION owns it and must
        /// release it; the last session out closes the window, Q118 (a)) or null when a
        /// window/Explorer already exists.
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
                    // Anything already holding Outlook open - the user's own window, or
                    // another server session's pin - makes a second one pure cost, and
                    // D33 says we create no surface we do not need. Only the last session
                    // out closes the pin (Q118 (a)), and this session is in that count, so
                    // relying on another session's is safe: it outlives that session.
                    return null;
                }

                folder = ((dynamic)namespaceObject).GetDefaultFolder(6); // olFolderInbox

                // 0 = olFolderDisplayNormal. Deliberately NOT followed by Display():
                // an Explorer that is never displayed owns an INVISIBLE window, which
                // pins the process without putting anything on screen (D49 probe row 2, Office LTSC 2021).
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
        /// Adds the Explorer a show-me call puts on screen - and never hands back an Explorer that
        /// already existed, a lifetime pin above all.
        /// <para>
        /// MEASURED on Office LTSC 2024 (16.0.17932, the unindexed test guest, 2026-10-03, D49 probe
        /// v3): <c>Explorers.Add</c> on the folder a NON-DISPLAYED Explorer already shows returns THAT
        /// Explorer - the same COM object, <c>Explorers.Count</c> unchanged - while an Add on any other
        /// folder makes a new one, and the non-displayed Explorer then keeps Outlook running after the
        /// new window is closed. The pin (<see cref="TryPinProcess"/>) is a non-displayed Explorer on
        /// the default Inbox, so a show-me call for that Inbox was handed the pin, displayed it, and the
        /// user's close took the pin - and Outlook - with it: the D49 regression the guest's live runs
        /// reported while the session still said it was pinned.
        /// </para>
        /// <para>
        /// So an Explorer that comes back as a pin, or without the count going up, is released -
        /// never displayed, never closed - and the Explorer is added on <paramref name="alternateFolder"/>
        /// instead; <paramref name="rerouted"/> tells the caller to navigate it to
        /// <paramref name="folder"/> once it is on screen. The count is checked as well as the pin
        /// registry because a pin another session made is reached through another apartment's proxy,
        /// whose pointer the registry does not hold. When the alternate is unavailable or comes back
        /// the same way, the answer is an error: an existing Explorer is never returned from here.
        /// </para>
        /// </summary>
        /// <param name="add"><c>Explorers.Add(folder, olFolderDisplayNormal)</c>.</param>
        /// <param name="countExplorers">A fresh <c>Explorers.Count</c>; negative when it cannot be read.</param>
        /// <param name="folder">The folder the caller wants on screen.</param>
        /// <param name="alternateFolder">Another folder to open the window on - the store's top folder. Called at most once; the result is released here.</param>
        /// <param name="rerouted">True when the returned Explorer was added on the alternate folder.</param>
        /// <param name="error">Content-free reason when nothing was returned.</param>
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

        /// <summary>An Explorer <c>Explorers.Add</c> did not create: a known pin, or the count did not go up.</summary>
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
        /// How long a direct read of the editor is retried, pumped, before it counts as refused. Cell B3 gave itself
        /// 2 s at 250 ms; every direct read of B1-B3, W6 and W7 answered at the first (220 of 220).
        /// </summary>
        internal const int DirectReadBudgetMilliseconds = 2_000;

        private const int DirectReadIntervalMilliseconds = 250;

        /// <summary>
        /// Has Outlook load Word with nothing shown, where it shows no window and has not loaded it yet: after that a draft's
        /// editor is read directly (<see cref="ObtainWordEditor"/>), and no compose window is ever activated. The page is put
        /// on <paramref name="openDraft"/>'s inspector, a stored draft opened by its id, which is closed without saving; the
        /// caller opens the draft again for its text. 1,005 times out of 1,005 it gave the editor and left the draft as it was
        /// (runbook 4.22). Under the registry's lock, so that sessions drafting at the same moment load Word once. True when
        /// the draft was opened for it, whatever came of it: without an editor the promotion follows.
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
                // Never saved: what is stored of the draft never gets the page.
                CloseUnsaved(inspector);
                OutlookComSession.Release(document);
                OutlookComSession.Release(inspector);
                OutlookComSession.Release(draft);
            }
        }

        /// <summary>Closes a compose window, if there is one, and keeps nothing of what it holds. An Outlook that refuses keeps it open.</summary>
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
        /// Q208 B: the draft's Word editor, by the route <see cref="SessionRegistryRules.DecideEditorRoute"/> picks -
        /// directly, or through the one promotion of this Outlook process - and what came of it recorded in the
        /// registry. The decision, the promotion and its record are made under the registry's lock, so a second
        /// session drafting at the same moment waits and then reads directly instead of promoting again: at most
        /// one compose window on screen per Outlook start, never one per draft. Returns the Word document, or null
        /// with <paramref name="error"/> (<see cref="ComErrorTokens.NoWordEditor"/> or
        /// <see cref="ComErrorTokens.ActivateFailed"/>, with the failure).
        /// <para>
        /// <paramref name="route"/> decides the commit: <see cref="DraftEditorRoute.Direct"/> commits with
        /// <see cref="DraftEdit.MarkChanged"/> and <c>Close(olSave)</c>; <see cref="DraftEditorRoute.Promote"/> with
        /// <c>CurrentItem.Save()</c> and <c>Close(olDiscard)</c>, as every promoted draft in W6 and W7 did. A direct read
        /// that is refused promotes this same inspector, so <paramref name="route"/> is then Promote.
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

            // Closing the draft's window makes Outlook keep its place for the next one, on both routes: it is on a monitor first.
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
                        // The windows are read under the lock: another session's promotion shows its window for a
                        // moment, and it holds this lock while it does.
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
                // No Outlook identity to record against (its process was not found at connect): the window alone
                // decides, and a window-less Outlook is promoted for every draft - the behaviour before Q208.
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

            // Refused: this same draft is promoted, so it is never composed as less than was asked while the one way that
            // unlocks the editor is left untried. The registry holds both, and the promotion is made under its lock.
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
        /// An edit made through a direct read was not kept (<see cref="DraftEdit.WasKept"/>): the next draft in this Outlook
        /// is promoted, and a promotion that works puts the direct read back in use.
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
        /// The editor of an inspector, read once, then pumped re-reads up to <see cref="DirectReadBudgetMilliseconds"/>.
        /// Nothing is shown, nothing is activated and nothing is added to the inspector. Without a promotion before it, an
        /// edit made through it is kept only when the open mail is changed before <c>Close(olSave)</c>
        /// (<see cref="DraftEdit.MarkChanged"/>). Null with the reason when the editor was refused: a window-less Outlook
        /// that was not promoted throws on Office LTSC 2021 ("The operation failed.", D49).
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

        /// <summary>
        /// True when OUTLOOK.EXE has a window a person could see - <c>IsWindowVisible</c>, so a minimized
        /// window counts: the user's own Outlook, or a show-me window. Then a draft's editor is read directly and no
        /// compose window is ever activated (Q208 B, cell B3).
        /// </summary>
        public static bool OutlookShowsAWindow()
        {
            try
            {
                return SnapshotOutlookWindows().Any(w => w.Visible);
            }
            catch (Exception ex) when (!(ex is OutOfMemoryException))
            {
                // Not knowing is treated as no window: the promotion is the route that works in both states.
                return false;
            }
        }

        /// <summary>
        /// The window handle of an Explorer or Inspector, through <c>IOleWindow</c>; 0 when Outlook will not say.
        /// It is how the registry records a lifetime pin, and how a pin another process made is recognised.
        /// </summary>
        internal static long TryGetWindowHandle(object? outlookWindowObject)
        {
            return NativeWindows.WindowOf(outlookWindowObject).ToInt64();
        }

        /// <summary>
        /// Shows a minimized window again as it was before, maximized or not. Outlook's own <c>WindowState</c> takes one of the
        /// two, and does not say which it was. Any other window stays as it is.
        /// </summary>
        internal static void ShowAgainWhereItStood(IntPtr window)
        {
            if (NativeWindows.IsIconic(window))
            {
                _ = NativeWindows.ShowWindow(window, NativeWindows.SW_RESTORE);
            }
        }

        /// <summary>
        /// True when <paramref name="window"/> still exists, belongs to the OUTLOOK.EXE with <paramref name="outlookPid"/>
        /// and is not visible - what a lifetime pin's window is.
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
        /// Closes the lifetime pin whose window is <paramref name="window"/>: the Explorer among
        /// <c>Application.Explorers</c> whose <c>IOleWindow</c> handle is that window, and only while that window is
        /// not visible - never a window a person could see, never an Explorer the registry did not record (Q118
        /// research). True when it was closed or no longer exists; false, with the reason, when it was left.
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
        /// Count of windows a HUMAN can currently see: visible, not minimized, on screen, and neither a tooltip nor its
        /// shadow (<see cref="NativeWindows.IsTooltipOrItsShadow"/>, Q230 (a)).
        /// </summary>
        public static int CountUserVisibleWindows() => UserVisibleWindowHandles().Count;

        /// <summary>
        /// The windows <see cref="CountUserVisibleWindows"/> counts, by handle: reads only, for a test that has
        /// to name the windows a count found rather than say how many. The count is this list's length, so the
        /// two have one filter; a test that takes both at one moment still says so when a window came or went
        /// between them.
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
    /// What a compose needs to choose its editor route and to record what came of it (Q208 B): the per-user
    /// registry and the Outlook process the session is attached to. Made by the session for each compose.
    /// </summary>
    internal sealed class DraftEditorGate
    {
        internal DraftEditorGate(OutlookSessionRegistry registry, ProcessStamp? outlook)
        {
            Registry = registry ?? throw new ArgumentNullException(nameof(registry));
            Outlook = outlook;
        }

        /// <summary>The registry the route is decided and recorded in.</summary>
        internal OutlookSessionRegistry Registry { get; }

        /// <summary>The Outlook process the session is attached to; null when its process was not found.</summary>
        internal ProcessStamp? Outlook { get; }

        /// <summary>The route the last compose through this gate took - a diagnostic.</summary>
        internal DraftEditorRoute? LastRoute { get; set; }

        /// <summary>How the last registry update went - a diagnostic.</summary>
        internal RegistryAccess? LastAccess { get; set; }
    }
}
