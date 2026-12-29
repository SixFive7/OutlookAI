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
    /// </summary>
    internal static class OneUndoStep
    {
        /// <summary>The most undo steps a failed change is followed back; past it the change is left standing and said.</summary>
        internal const int MostSteps = 100;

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

        /// <summary>What the change that runs on this thread is given to call; null when none runs.</summary>
        [ThreadStatic]
        private static Action? _running;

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
        public static Outcome Run(object document, string name, Action change) => Run(document, name, _ => change());

        /// <summary>
        /// As the first, for a change that ends by saying why: what <paramref name="change"/> returns, when it is not null, is
        /// the failure, and what it had done by then is taken back.
        /// </summary>
        public static Outcome Run(object document, string name, Func<string?> change) => Run(document, name, _ =>
        {
            string? failure = change();
            if (failure != null)
            {
                throw new DraftWriteException(failure);
            }
        });

        /// <summary>
        /// As the other, for a change of format as well: <paramref name="change"/> calls what it is given after each step that
        /// the document's text does not show, because from the text alone there would then seem to be nothing to take back.
        /// </summary>
        public static Outcome Run(object document, string name, Action<Action> change)
        {
            if (_running != null)
            {
                return RunAsPart(change, _running);
            }

            int formatted = 0;

            // Read before anything is touched: a document that cannot be read is not written into either.
            string before = ComposeDocument.ReadWholeText(document);
            bool recording = StartRecord(document, name);
            try
            {
                _running = () => formatted++;
                change(_running);
            }
            catch (Exception ex)
            {
                _running = null;
                EndRecord(document, recording);
                bool takenBack = TakeBack(document, before, formatted, recording);
                if (IsOutcome(ex))
                {
                    return new Outcome(Describe(ex), partlyChanged: !takenBack);
                }

                throw;
            }
            finally
            {
                _running = null;
            }

            EndRecord(document, recording);
            return new Outcome(null, partlyChanged: false);
        }

        private static Outcome RunAsPart(Action<Action> change, Action formatted)
        {
            try
            {
                change(formatted);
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
        /// Undoes step by step until the document holds what it held before. Nothing is undone when nothing changed: the
        /// step on top is then the person's own. When the steps do not lead back there, or Word stops answering on the way,
        /// they are redone, for the same reason. Of the change's steps <paramref name="formatted"/> do not show in the text;
        /// <paramref name="recorded"/>, all of them are one.
        /// </summary>
        private static bool TakeBack(object document, string before, int formatted, bool recorded)
        {
            dynamic doc = document;
            int undone = 0;
            int unseen = 0;
            try
            {
                string now = ComposeDocument.ReadWholeText(document);
                while (now != before || (recorded ? undone == 0 && formatted > 0 : unseen < formatted))
                {
                    if (undone >= MostSteps || !(bool)doc.Undo(1))
                    {
                        if (now == before)
                        {
                            // Word has no more steps, so none of the change's either.
                            return true;
                        }

                        PutBack(document, undone);
                        return false;
                    }

                    undone++;
                    string last = now;
                    now = ComposeDocument.ReadWholeText(document);
                    if (last == before && now != before)
                    {
                        // The text was back already: what went now was the person's.
                        PutBack(document, 1);
                        return true;
                    }

                    unseen += now == last ? 1 : 0;
                }

                return true;
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
                PutBack(document, undone);
                return false;
            }
        }

        private static void PutBack(object document, int undone)
        {
            try
            {
                if (undone > 0)
                {
                    _ = ((dynamic)document).Redo(undone);
                }
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
                // The change is reported as one that may stand in part, which is all that is left to say.
            }
        }

        /// <summary>Best effort: without a record the change stands all the same, as more undo steps than one.</summary>
        private static bool StartRecord(object document, string name)
        {
            return OnRecord(document, record => ((dynamic)record).StartCustomRecord(name));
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
