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
    /// back itself when it fails halfway.
    /// <para>
    /// By itself a rewrite of a draft with a picture and a table is some ten undo steps in Outlook's compose window; inside a
    /// custom undo record it is one.
    /// </para>
    /// <para>
    /// A person types on while the mail server changes their open draft, a call at a time, and their keys are steps too. And the
    /// record is the one of all of Word: what somebody does in another mail can end it, and what follows in this one is then steps
    /// of its own. So the change sets a mark of its own, a hidden bookmark, as its first step. It goes when the change is undone,
    /// and never is a step undone below it: that is theirs, or a change made before this one. What they typed while the change was
    /// made goes with it.
    /// </para>
    /// <para>
    /// Word's Track Changes is off meanwhile, and on again afterwards. With it on, what a rewrite replaces stays in the draft,
    /// struck through, and the new text stands beside it.
    /// </para>
    /// </summary>
    internal static class OneUndoStep
    {
        /// <summary>
        /// The most undo steps a failed change is followed back; past it the change is left standing and said. A person's keys in
        /// that moment and the steps of a rewrite without a record are far fewer.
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

            public string? Error { get; }

            /// <summary>It failed, and what it had done by then could not all be taken back.</summary>
            public bool PartlyChanged { get; }
        }

        /// <summary>Whether a change runs on this thread.</summary>
        [ThreadStatic]
        private static bool _running;

        /// <summary>
        /// As the other, for a change that saves the mail itself and ends by saying why: what <paramref name="change"/> returns,
        /// when it is not null, is the failure, and what it had done by then is taken back. The mark would be saved with the mail,
        /// so here it is set only when the change failed, and where the record has ended by then the change stands.
        /// </summary>
        public static Outcome Run(object document, string name, Func<string?> change) =>
            Run(document, name, OrThrow(change), save: null, marksFirst: false);

        /// <summary>
        /// As the other, for a change after which the mail is saved: what <paramref name="change"/> or <paramref name="save"/>
        /// returns, when it is not null, is the failure. The mark is gone when <paramref name="save"/> runs, so it is not saved
        /// with the mail, and a save that failed is taken back with the change.
        /// </summary>
        public static Outcome Run(object document, string name, Func<string?> change, Func<string?> save) =>
            Run(document, name, OrThrow(change), OrThrow(save), marksFirst: true);

        private static Action OrThrow(Func<string?> work) => () =>
        {
            string? failure = work();
            if (failure != null)
            {
                throw new DraftWriteException(failure);
            }
        };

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
        public static Outcome Run(object document, string name, Action change) => Run(document, name, change, save: null, marksFirst: true);

        private static Outcome Run(object document, string name, Action change, Action? save, bool marksFirst)
        {
            if (_running)
            {
                return RunAsPart(save == null ? change : change + save);
            }

            // Read before anything is touched: a document that cannot be read is not written into either.
            string before = WordRange.ReadWholeText(document);
            bool tracked = Tracks(document);
            if (tracked)
            {
                Track(document, false);
            }

            bool recording = StartRecord(document, name);
            bool begun = false;

            // Whether the mark goes by a step of its own: it is there again once what was done after it is undone.
            bool goesAlone = !recording;
            try
            {
                if (marksFirst || !recording)
                {
                    SetMark(document);
                }

                _running = begun = true;
                change();
                if ((marksFirst || !recording) && HasMark(document))
                {
                    goesAlone = !recording || !IsRecording(document);
                    RemoveMark(document);
                }

                save?.Invoke();
                EndRecord(document, recording);
            }
            catch (Exception ex)
            {
                _running = false;
                bool takenBack = true;
                if (begun)
                {
                    takenBack = TakeBack(document, recording, goesAlone, before);
                }
                else
                {
                    EndRecord(document, recording);
                }

                if (IsOutcome(ex))
                {
                    return new Outcome(Describe(ex), partlyChanged: !takenBack);
                }

                throw;
            }
            finally
            {
                _running = false;
                if (tracked)
                {
                    Track(document, true);
                }
            }

            return new Outcome(null, partlyChanged: false);
        }

        /// <summary>
        /// Ends the record of a change that failed and takes the change back. True only when it is gone: where no mark tells which
        /// steps are the change's, none is undone.
        /// </summary>
        /// <param name="document">The mail.</param>
        /// <param name="recording">Whether a record was begun.</param>
        /// <param name="goesAlone">Whether the mark went by a step of its own.</param>
        /// <param name="before">The text before the change.</param>
        private static bool TakeBack(object document, bool recording, bool goesAlone, string before)
        {
            string made = before;
            bool marked = goesAlone;
            try
            {
                marked = marked || HasMark(document);
                if (!marked && IsRecording(document))
                {
                    made = WordRange.ReadWholeText(document);
                    SetMark(document);
                    marked = true;
                }
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
            }

            EndRecord(document, recording);

            // Word can say that it records while nothing of this mail is in the record. Then the mark alone was undone.
            return marked && UndoToTheMark(document) && (made == before || !IsWhatItHolds(document, made));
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
        private static bool UndoToTheMark(object document)
        {
            int undone = 0;
            try
            {
                // Two calls a step and no more, on one list of the marks: a person who types fast puts a key on top every 15 ms,
                // and a slower loop undoes those keys only and never reaches the change below them.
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
                // The change is reported as one that may stand in part.
            }

            return false;
        }

        private static bool HasMark(object document) => OnBookmarks(document, bookmarks => (bool)((dynamic)bookmarks).Exists(Mark));

        private static bool IsWhatItHolds(object document, string text)
        {
            try
            {
                return WordRange.ReadWholeText(document) == text;
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
                return true;
            }
        }

        /// <summary>On the last paragraph mark of the mail, which no change takes out.</summary>
        private static void SetMark(object document) => OnBookmarks(document, bookmarks =>
        {
            object? last = null;
            object? mark = null;
            try
            {
                int end = WordRange.GetDocumentEnd(document);
                last = ((dynamic)document).Range(Math.Max(0, end - 1), end);
                mark = ((dynamic)bookmarks).Add(Mark, last);
                return true;
            }
            finally
            {
                ComObjects.Release(mark);
                ComObjects.Release(last);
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

                // Exists() sees a hidden bookmark only while they are shown.
                ((dynamic)bookmarks!).ShowHidden = true;
                return ask(bookmarks!);
            }
            finally
            {
                ComObjects.Release(bookmarks);
            }
        }

        /// <summary>Whether Word tracks changes in this mail; no when it does not say.</summary>
        private static bool Tracks(object document)
        {
            try
            {
                return (bool)((dynamic)document).TrackRevisions;
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
                return false;
            }
        }

        /// <summary>Best effort: the change says itself when it does not come out as it should.</summary>
        private static void Track(object document, bool on)
        {
            try
            {
                ((dynamic)document).TrackRevisions = on;
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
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
