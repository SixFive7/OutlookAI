// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.IO;

namespace OutlookAI.Core.AddIn
{
    /// <summary>Why a write into a draft was given up, in words for the person or the agent that asked for it.</summary>
    internal sealed class DraftWriteException : Exception
    {
        public DraftWriteException(string message)
            : base(message)
        {
        }
    }

    /// <summary>
    /// Runs one change of a Word document as one undo step, so that one Ctrl+Z takes the whole change back, and takes it
    /// back itself when it fails halfway. Late-bound, like <see cref="ComposeDocument"/>.
    /// <para>
    /// Measured in Outlook's compose window on 2026-12-26 (<c>LiveDraftObjectProbeTests</c>): a rewrite of a draft with a
    /// picture and a table is 11 undo steps by itself, and one inside a custom undo record, after which that one step
    /// brings back the text, the picture, the table and the signature's marker.
    /// </para>
    /// <para>
    /// A person types on while the mail server changes his open draft, a call at a time, and his keys are steps too. So the
    /// change sets a mark of its own, a hidden bookmark, which goes when the change is undone, and never is a step undone
    /// below it: that is his, or a change made before this one. What he typed while the change was made goes with it.
    /// </para>
    /// </summary>
    internal static class OneUndoStep
    {
        /// <summary>
        /// The most undo steps a failed change is followed back; past it the change is left standing and said. A person's keys
        /// are far fewer in the moment that takes, and without a record a rewrite is some ten steps.
        /// </summary>
        internal const int MostSteps = 100;

        /// <summary>
        /// The change's own mark: a name that starts with an underscore is a bookmark Word does not show. It does not say whose
        /// it is, because a Ctrl+Y after a change that was taken back brings it into the mail.
        /// </summary>
        internal const string Mark = "_ThisChange";

        /// <summary>What became of the change.</summary>
        internal readonly struct Outcome
        {
            public Outcome(string? error, bool partlyChanged)
            {
                Error = error;
                PartlyChanged = partlyChanged;
            }

            /// <summary>Why it failed; null when it did not.</summary>
            public string? Error { get; }

            /// <summary>It failed, and what it had done by then could not all be taken back.</summary>
            public bool PartlyChanged { get; }
        }

        /// <summary>Whether a change runs on this thread.</summary>
        [ThreadStatic]
        private static bool _running;

        /// <summary>
        /// As the other, for a change that ends by saying why: what <paramref name="change"/> returns, when it is not null, is
        /// the failure, and what it had done by then is taken back.
        /// </summary>
        public static Outcome Run(object document, string name, Func<string?> change) => Run(document, name, () =>
        {
            string? failure = change();
            if (failure != null)
            {
                throw new DraftWriteException(failure);
            }
        });

        /// <summary>
        /// Runs <paramref name="change"/> on <paramref name="document"/>. A failed COM call, a
        /// <see cref="DraftWriteException"/> or a file that could not be written - an HTML body goes to Word through one -
        /// ends it, is taken back and is the outcome; any other exception is taken back too and thrown on.
        /// <paramref name="name"/> is what Word shows behind "Undo".
        /// <para>
        /// A change that another one is made of - a signature and a body, written by one <c>update_draft</c> - is part of that
        /// one's step and is not taken back by itself: the outer change ends too when it gets a failure, and takes back both.
        /// </para>
        /// </summary>
        public static Outcome Run(object document, string name, Action change)
        {
            if (_running)
            {
                return RunAsPart(change);
            }

            // Read before anything is touched: a document that cannot be read is not written into either.
            _ = ComposeDocument.ReadWholeText(document);
            bool recording = StartRecord(document, name);
            bool marked = false;
            try
            {
                if (!recording)
                {
                    // Then the change is many steps, and the mark is the first of them.
                    SetMark(document);
                    marked = true;
                }

                _running = true;
                change();
                if (marked && HasMark(document))
                {
                    RemoveMark(document);
                }
            }
            catch (Exception ex)
            {
                _running = false;
                bool nothingWritten = !recording && !marked;
                marked = marked || (recording && IsRecording(document) && TrySetMark(document));
                EndRecord(document, recording);
                bool takenBack = nothingWritten || (marked && TakeBack(document));
                if (IsOutcome(ex))
                {
                    return new Outcome(Describe(ex), partlyChanged: !takenBack);
                }

                throw;
            }
            finally
            {
                _running = false;
            }

            EndRecord(document, recording);
            return new Outcome(null, partlyChanged: false);
        }

        private static Outcome RunAsPart(Action change)
        {
            try
            {
                change();
                return new Outcome(null, partlyChanged: false);
            }
            catch (Exception ex) when (IsOutcome(ex))
            {
                return new Outcome(Describe(ex), partlyChanged: false);
            }
        }

        private static bool IsOutcome(Exception ex) =>
            ex is DraftWriteException || ComObjects.IsCallFailure(ex) || ex is IOException || ex is UnauthorizedAccessException;

        private static string Describe(Exception ex) => ex is DraftWriteException ? ex.Message : ComObjects.DescribeFailure(ex);

        /// <summary>
        /// Undoes step by step until the change's mark has been there and is gone, which is when the change is undone. When Word
        /// does not go that far, what was undone is done again and the change stands: true only when it was taken back.
        /// </summary>
        private static bool TakeBack(object document)
        {
            int undone = 0;
            try
            {
                // Two calls a step and no more, on one list of the marks: with more of them each step undid the one key that a
                // person who types fast had put on top meanwhile, and the change below it was never reached (15 ms a key).
                bool gone = OnBookmarks(document, bookmarks =>
                {
                    bool seen = false;
                    while (true)
                    {
                        bool there = (bool)((dynamic)bookmarks).Exists(Mark);
                        if (seen && !there)
                        {
                            return true;
                        }

                        seen |= there;
                        if (undone >= MostSteps || !(bool)((dynamic)document).Undo(1))
                        {
                            return false;
                        }

                        undone++;
                    }
                });
                if (gone)
                {
                    return true;
                }
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
            }

            try
            {
                if (undone > 0)
                {
                    _ = ((dynamic)document).Redo(undone);
                }

                if (HasMark(document))
                {
                    RemoveMark(document);
                }
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
                // The change is reported as one that may stand in part, which is all that is left to say.
            }

            return false;
        }

        private static bool HasMark(object document) => OnBookmarks(document, bookmarks => (bool)((dynamic)bookmarks).Exists(Mark));

        private static bool TrySetMark(object document)
        {
            try
            {
                SetMark(document);
                return true;
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
                return false;
            }
        }

        private static void SetMark(object document) => OnBookmarks(document, bookmarks =>
        {
            object? start = null;
            object? mark = null;
            try
            {
                start = ((dynamic)document).Range(0, 0);
                mark = ((dynamic)bookmarks).Add(Mark, start);
                return true;
            }
            finally
            {
                ComObjects.Release(mark);
                ComObjects.Release(start);
            }
        });

        private static void RemoveMark(object document) => OnBookmarks(document, bookmarks =>
        {
            object? mark = null;
            try
            {
                mark = ((dynamic)bookmarks).Item(Mark);
                ((dynamic)mark!).Delete();
                return true;
            }
            finally
            {
                ComObjects.Release(mark);
            }
        });

        private static bool OnBookmarks(object document, Func<object, bool> ask)
        {
            object? bookmarks = null;
            try
            {
                bookmarks = ((dynamic)document).Bookmarks;

                // A hidden bookmark is there for Exists() only while they are shown.
                ((dynamic)bookmarks!).ShowHidden = true;
                return ask(bookmarks!);
            }
            finally
            {
                ComObjects.Release(bookmarks);
            }
        }

        /// <summary>Best effort: without a record the change stands all the same, as more undo steps than one.</summary>
        private static bool StartRecord(object document, string name)
        {
            return OnRecord(document, record => ((dynamic)record).StartCustomRecord(name));
        }

        /// <summary>Whether the change's record is still open: a mark set after it would be a step of its own.</summary>
        private static bool IsRecording(object document)
        {
            bool open = false;
            return OnRecord(document, record => open = (bool)((dynamic)record).IsRecordingCustomRecord) && open;
        }

        private static void EndRecord(object document, bool recording)
        {
            if (recording)
            {
                _ = OnRecord(document, record => ((dynamic)record).EndCustomRecord());
            }
        }

        private static bool OnRecord(object document, Action<object> act)
        {
            dynamic doc = document;
            object? application = null;
            object? record = null;
            try
            {
                application = doc.Application;
                record = ((dynamic)application!).UndoRecord;
                act(record!);
                return true;
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
                return false;
            }
            finally
            {
                ComObjects.Release(record);
                ComObjects.Release(application);
            }
        }
    }
}
