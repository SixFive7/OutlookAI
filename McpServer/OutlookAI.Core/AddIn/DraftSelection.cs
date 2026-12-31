// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// The part of a draft a person selected, held as a Word range from the moment it is read until the text that takes its
    /// place comes back: a range moves along when somebody types above it. Late-bound, like <see cref="ComposeDocument"/>.
    /// </summary>
    public sealed class DraftSelection : IDisposable
    {
        internal const string NothingSelected = "Select some text in your draft first.";

        internal const string OutsideTheDraft =
            "What you selected is in the signature or the quoted mail. Select text in your own draft.";

        internal const string AcrossCells =
            "Your selection starts or ends inside a table, or runs over more than one cell. Select text inside one cell, or text "
            + "above or below the table with the whole table.";

        internal const string NoText =
            "What you selected is a picture, a table or another object, without text beside it. Select the text to change.";

        internal const string InPieces = "Select one piece of text, not a block.";

        internal const string AnotherWindow =
            "The text you selected last is in another window. Select it in this draft again, and then click the button.";

        private const string Floats =
            "What you selected holds a drawing that floats beside the text. Set it to In Line with Text, or select less, and try "
            + "again.";

        internal const string Gone = "The text you selected is no longer in the draft.";

        private const string UndoName = "AI edit of the selection";

        private object _range;
        private string _held;
        private IReadOnlyList<int> _numbers;

        private DraftSelection(object range, string held, string text, IReadOnlyList<int> numbers)
        {
            _range = range;
            _held = held;
            _numbers = numbers;
            Text = text;
        }

        /// <summary>
        /// What is selected, without the spaces and paragraph marks around it. A picture, table or other object in it is its
        /// token, under the number it has in <see cref="ComposeDocument.ReadDraftText"/>.
        /// </summary>
        public string Text { get; private set; }

        /// <summary>
        /// What is selected in the draft of <paramref name="document"/>, or null and in <paramref name="refusal"/> what the
        /// person should do instead. Of a selection that runs on into the signature or the quoted mail, the draft's part.
        /// </summary>
        public static DraftSelection? Take(object document, out string? refusal)
        {
            object? selection = null;
            object? selected = null;
            try
            {
                selection = SelectionIn(document);
                if (selection == null)
                {
                    refusal = AnotherWindow;
                    return null;
                }

                if ((int)((dynamic)selection).Type == 6)
                {
                    // wdSelectionBlock: the range runs from its first to its last character, over text the person did not
                    // select. A row or column of cells is told by its cell marks.
                    refusal = InPieces;
                    return null;
                }

                selected = ((dynamic)selection).Range;
                if ((int)((dynamic)selected!).StoryType != 1)
                {
                    // Not wdMainTextStory: a text box or a header, whose positions count from its own start.
                    refusal = OutsideTheDraft;
                    return null;
                }

                return Read(document, (int)((dynamic)selected).Start, (int)((dynamic)selected).End, out refusal);
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
                refusal = "Outlook did not say what is selected (" + ComObjects.DescribeFailure(ex) + "). Try again in a moment.";
                return null;
            }
            finally
            {
                ComObjects.Release(selected);
                ComObjects.Release(selection);
            }
        }

        /// <summary>
        /// Reads it again where it stands now: the person can have worked in it, or put a picture above it, which gives those in
        /// it other numbers. An <see cref="InvalidOperationException"/>, in words for the person at the window, when nothing of
        /// it is left or it cannot be edited as it is now.
        /// </summary>
        public void ReadAgain(object document)
        {
            int start = (int)((dynamic)_range).Start;
            int end = (int)((dynamic)_range).End;
            DraftSelection? now = null;
            string? refusal = Gone;
            if (end > start)
            {
                now = Read(document, start, end, out refusal);
            }

            if (now == null)
            {
                throw new InvalidOperationException(
                    (refusal == NothingSelected || refusal == OutsideTheDraft ? Gone : refusal)
                    + " Claude's answer was not put in, and the draft is as you have it.");
            }

            ComObjects.Release(_range);
            _range = now._range;
            _held = now._held;
            _numbers = now._numbers;
            Text = now.Text;
        }

        /// <summary>What <c>[start, end)</c> of the document is as a selection, or null and in <paramref name="refusal"/> why not.</summary>
        private static DraftSelection? Read(object document, int start, int end, out string? refusal)
        {
            object? range = null;
            try
            {
                int draftEnd = ComposeDocument.FindDraftEnd(document);
                end = Math.Min(end, draftEnd);
                if (start >= draftEnd)
                {
                    refusal = OutsideTheDraft;
                    return null;
                }

                DraftLook look = DraftLook.At(document, end, links: true, selectionStart: start);
                if (look.Failure != null || look.Unplaced > 0)
                {
                    refusal = look.Failure != null ? ComposeDocument.LookRefusal(look.Failure, string.Empty) + "." : Floats;
                    return null;
                }

                IReadOnlyList<DraftObject> objects = look.Objects;
                Trim(document, objects, ref start, ref end);
                if (end <= start)
                {
                    refusal = NothingSelected;
                    return null;
                }

                if (CutsATable(document, objects, start, end))
                {
                    refusal = AcrossCells;
                    return null;
                }

                List<DraftObject> numbered = UnderTheDraftsNumbers(objects, DraftObjectScan.Find(document, 0, draftEnd, selected: false, links: true));
                string text = ComposeDocument.ReadShown(document, start, end, numbered);
                if (string.IsNullOrWhiteSpace(ObjectTokens.Any.Replace(text, string.Empty)))
                {
                    refusal = NoText;
                    return null;
                }

                range = ((dynamic)document).Range(start, end);
                DraftSelection taken = new DraftSelection(
                    range!, ComposeDocument.RangeText(document, start, end), text, numbered.Select(o => o.Number).ToList());
                range = null;
                refusal = null;
                return taken;
            }
            finally
            {
                ComObjects.Release(range);
            }
        }

        /// <summary>
        /// Puts <paramref name="text"/>, one paragraph a line, in the place of the selection and touches nothing beside it:
        /// one undo step, taken back when it fails (<see cref="OneUndoStep"/>). A picture, table or other object in the
        /// selection stays unless <paramref name="options"/> names it, as in a rewrite of the whole draft.
        /// </summary>
        public (bool Written, string? Error) Replace(
            object document, string text, DraftWriteOptions options, out DraftWriteReport report)
        {
            report = DraftWriteReport.Nothing;
            try
            {
                int start = (int)((dynamic)_range).Start;
                int end = (int)((dynamic)_range).End;
                if (end <= start || ComposeDocument.RangeText(document, start, end) != _held)
                {
                    return (false, "the selected text changed while the AI was at work");
                }

                DraftLook look = DraftLook.At(document, end, links: true, selectionStart: start);
                if (look.Failure != null || look.Objects.Count != _numbers.Count)
                {
                    return (false, ComposeDocument.LookRefusal(look.Failure ?? "not the same as before", ", so nothing was written"));
                }

                if (look.Unplaced > 0)
                {
                    // Put there while the AI was at work: it stands in no place of the text, so the text held does not show it.
                    return (false, ComposeDocument.FloatingDrawingRefusal);
                }

                List<DraftObject> objects = look.Objects.Select((o, i) => o.WithNumber(_numbers[i])).ToList();
                string TextOf(DraftObject o) => ComposeDocument.RangeText(document, o.Start, o.End);
                HashSet<int> going = options.Choose(objects, TextOf, out string? refusal);
                if (refusal != null)
                {
                    return (false, refusal);
                }

                DraftWriteReport written = DraftWriteReport.Nothing;
                OneUndoStep.Outcome outcome = OneUndoStep.Run(document, UndoName, () =>
                    written = Write(document, start, end, Trimmed(text ?? string.Empty), objects, going, TextOf));
                report = outcome.Error == null ? written : DraftWriteReport.Failed(outcome.PartlyChanged);
                return (outcome.Error == null, outcome.Error);
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
                return (false, ComObjects.DescribeFailure(ex));
            }
        }

        /// <summary>
        /// The answer without the spaces around it, which the selection was read without. The ones in front of an item that
        /// stands deeper in its list are no such spaces.
        /// </summary>
        private string Trimmed(string answer)
        {
            string text = answer.Trim('\r', '\n').TrimEnd(' ');
            return this.Text.StartsWith(" ", StringComparison.Ordinal) ? text : text.TrimStart(' ');
        }

        /// <summary>Lets go of the range.</summary>
        public void Dispose() => ComObjects.Release(_range);

        private static DraftWriteReport Write(
            object document, int start, int end, string text, IReadOnlyList<DraftObject> objects, HashSet<int> going,
            Func<DraftObject, string> textOf)
        {
            int draftEnd = ComposeDocument.FindDraftEnd(document);
            int documentEnd = ComposeDocument.GetDocumentEnd(document);
            List<string> removed = objects.Where(o => going.Contains(o.Number))
                .Select(o => DraftWriteOptions.TokenOf(o, textOf, ObjectTokens.ShortNoteLimit)).ToList();
            List<DraftObject> staying = ComposeDocument.TakeOut(
                document, objects, going, start, end, selected: true, links: true, out int left, out int shapesRemoved);

            // Text below a table that ends the selection would run into the paragraph that follows it.
            bool endsInTable = staying.Count > 0 && staying[staying.Count - 1] is { Kind: DraftObjectKind.Table } last && last.End == left;
            DraftWritePlan plan = DraftRewrite.Write(
                document, start, left, draftEnd - (end - left), text, staying, endsInTable, freshLook: null, out bool unchanged);

            int moved = ComposeDocument.GetDocumentEnd(document) - documentEnd;
            if (ComposeDocument.FindDraftEnd(document) != draftEnd + moved)
            {
                // Text put in right before a bookmark can end up inside it: the signature would have grown by the edit.
                throw new DraftWriteException("the new text would have run into the signature or the quoted mail");
            }

            List<DraftObject> kept = staying.Count > 0
                ? DraftObjectScan.Find(document, start, Math.Max(start, end + moved), selected: true, links: true).ToList()
                : staying;
            IReadOnlyDictionary<DraftObjectKind, int> missing = DraftObject.Missing(staying, kept);
            if (missing.Count > 0)
            {
                throw new DraftWriteException("the edit would have taken " + DraftObject.Describe(missing) + " out of the draft");
            }

            return new DraftWriteReport(
                kept.Select(o => DraftWriteOptions.TokenOf(o, textOf, ObjectTokens.ShortNoteLimit)).ToList(), removed, shapesRemoved,
                plan.OutOfOrder, plan.UnknownTokens, partlyChanged: false)
            {
                Unchanged = unchanged && going.Count == 0,
            };
        }

        /// <summary>
        /// The selection in the window of <paramref name="document"/>, or null when Word's is another window's: Word has one
        /// for the window worked in last, and does not hand out a mail's own (<c>ActiveWindow</c> "is not available in
        /// e-mail", measured 2026-12-28).
        /// </summary>
        private static object? SelectionIn(object document)
        {
            object? application = null;
            object? selection = null;
            object? owner = null;
            try
            {
                application = ((dynamic)document).Application;
                selection = ((dynamic)application!).Selection;
                owner = ((dynamic)selection!).Document;
                if (!ComObjects.SameObject(owner, document))
                {
                    return null;
                }

                object? own = selection;
                selection = null;
                return own;
            }
            finally
            {
                ComObjects.Release(selection);
                ComObjects.Release(application);
                ComObjects.Release(owner);
            }
        }

        /// <summary>
        /// Leaves the spaces and paragraph marks at both ends out of the selection: the marks carry the paragraphs' format,
        /// and an answer comes back without them. Never into an object.
        /// </summary>
        private static void Trim(object document, IReadOnlyList<DraftObject> objects, ref int start, ref int end)
        {
            int first = objects.Count > 0 ? objects[0].Start : end;
            int last = objects.Count > 0 ? objects[objects.Count - 1].End : start;
            while (start < first && IsBlank(document, start))
            {
                start++;
            }

            while (end > Math.Max(last, start) && IsBlank(document, end - 1))
            {
                end--;
            }
        }

        private static bool IsBlank(object document, int position)
        {
            string text = ComposeDocument.RangeText(document, position, position + 1);
            return text.Length > 0 && text.All(c => c != '\a' && (char.IsWhiteSpace(c) || c == '\v'));
        }

        /// <summary>Whether the selection holds part of a table: one that reaches past it, or cell marks of the one it is in.</summary>
        private static bool CutsATable(object document, IReadOnlyList<DraftObject> objects, int start, int end)
        {
            int at = start;
            foreach (DraftObject found in objects)
            {
                if (found.Start < start || found.End > end || HoldsCellMark(document, at, found.Start))
                {
                    return true;
                }

                at = found.End;
            }

            return HoldsCellMark(document, at, end);
        }

        private static bool HoldsCellMark(object document, int start, int end) =>
            ComposeDocument.RangeText(document, start, end).IndexOf('\a') >= 0;

        /// <summary>
        /// The selection's objects under the numbers they have in the whole draft, which the AI reads as well. One that has
        /// none there, a picture in the cell the selection is in, gets the next free number.
        /// </summary>
        private static List<DraftObject> UnderTheDraftsNumbers(IReadOnlyList<DraftObject> objects, IReadOnlyList<DraftObject> draft)
        {
            int free = draft.Count;
            return objects.Select(o => o.WithNumber(
                draft.FirstOrDefault(d => d.Start == o.Start && d.End == o.End)?.Number ?? ++free)).ToList();
        }
    }
}
