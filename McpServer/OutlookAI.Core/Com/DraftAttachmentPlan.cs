// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// One name, and the places at which the draft has it, every one of which is to be deleted. They are read before anything
    /// is attached: <c>Attachments.Add</c> puts a file at the end, so what is there before keeps its place.
    /// </summary>
    public sealed class DraftAttachmentRemoval
    {
        public DraftAttachmentRemoval(string fileName, IReadOnlyList<int> positions)
        {
            FileName = fileName;
            Positions = positions;
        }

        /// <summary>Attachment file name to match, case-insensitively.</summary>
        public string FileName { get; }

        /// <summary>The places in the draft's Attachments, counted from 1, lowest first.</summary>
        public IReadOnlyList<int> Positions { get; }
    }

    /// <summary>
    /// What one <c>update_draft</c> call still has to do to a draft's attachments, from what was asked and what the draft has
    /// now.
    /// <para>
    /// The Outlook helper can be ended halfway through a call, and the call is then repeated. To remove and attach everything
    /// once more would take off what the first attempt attached, or attach it twice. So the plan works towards how the draft has
    /// to end, by file name:
    /// </para>
    /// <list type="bullet">
    /// <item><description>
    /// A name to remove ends with exactly the files of that name that are to be attached: every instance goes, and every file is
    /// attached. When an earlier attempt did that already it is done again, because by its name the old copy cannot be told from
    /// the new one.
    /// </description></item>
    /// <item><description>
    /// A name only to attach ends with what the draft had before and the files asked for. What is short of that is attached: the
    /// last ones, because files are attached in the order asked.
    /// </description></item>
    /// <item><description>Any other name is not touched.</description></item>
    /// </list>
    /// <para>
    /// On a first attempt "before" and "now" are the same list, and the plan is to remove every match and attach everything.
    /// </para>
    /// </summary>
    public static class DraftAttachmentPlan
    {
        /// <summary>
        /// The plan for one attempt: for a repeat with the names recorded before the first attempt, otherwise with the draft's
        /// own. To take the draft's own names for a repeat goes wrong without a sign: what the first attempt attached is attached
        /// again.
        /// </summary>
        public static DraftAttachmentWork BuildForAttempt(
            ComDraftUpdateResume? resume,
            IReadOnlyList<string> namesNow,
            IReadOnlyList<string> addPaths,
            IReadOnlyList<string> removeNames)
        {
            return Build(resume?.AttachmentNamesBefore ?? namesNow, namesNow, addPaths, removeNames);
        }

        /// <summary>
        /// The plan. <paramref name="namesBefore"/> are the names the draft had before the first attempt: on a first attempt
        /// <paramref name="namesNow"/>.
        /// </summary>
        public static DraftAttachmentWork Build(
            IReadOnlyList<string> namesBefore,
            IReadOnlyList<string> namesNow,
            IReadOnlyList<string> addPaths,
            IReadOnlyList<string> removeNames)
        {
            if (namesBefore == null)
            {
                throw new ArgumentNullException(nameof(namesBefore));
            }

            if (namesNow == null)
            {
                throw new ArgumentNullException(nameof(namesNow));
            }

            if (addPaths == null)
            {
                throw new ArgumentNullException(nameof(addPaths));
            }

            if (removeNames == null)
            {
                throw new ArgumentNullException(nameof(removeNames));
            }

            Dictionary<string, int> before = Count(namesBefore);
            Dictionary<string, int> now = Count(namesNow);
            HashSet<string> remove = new HashSet<string>(removeNames, StringComparer.OrdinalIgnoreCase);

            List<string> pathsToAdd = new List<string>();
            List<string> alreadyOn = new List<string>();
            List<DraftAttachmentRemoval> removals = new List<DraftAttachmentRemoval>();

            // By file name, because that is all Outlook knows of an attachment: two paths that end in "report.pdf" are one name
            // to it.
            foreach (IGrouping<string, string> group in addPaths
                .GroupBy(p => Path.GetFileName(p) ?? string.Empty, StringComparer.OrdinalIgnoreCase))
            {
                List<string> paths = group.ToList();
                if (remove.Contains(group.Key))
                {
                    // Replace: the old copies go, all requested copies come back.
                    pathsToAdd.AddRange(paths);
                    continue;
                }

                int target = Lookup(before, group.Key) + paths.Count;
                int shortfall = target - Lookup(now, group.Key);
                int outstanding = Math.Max(0, Math.Min(shortfall, paths.Count));
                for (int i = paths.Count - outstanding; i < paths.Count; i++)
                {
                    pathsToAdd.Add(paths[i]);
                }

                for (int i = 0; i < paths.Count - outstanding; i++)
                {
                    alreadyOn.Add(group.Key);
                }
            }

            // Looked for in the draft as it is now, so that what this call attaches is never among them.
            List<string> alreadyOff = new List<string>();
            foreach (string name in removeNames.Distinct(StringComparer.OrdinalIgnoreCase))
            {
                int[] present = Enumerable.Range(1, namesNow.Count)
                    .Where(i => string.Equals(namesNow[i - 1], name, StringComparison.OrdinalIgnoreCase))
                    .ToArray();
                if (present.Length > 0)
                {
                    removals.Add(new DraftAttachmentRemoval(name, present));
                }
                else if (Lookup(before, name) > 0)
                {
                    // It was there before the first attempt and is gone, so that attempt removed it: what was asked holds.
                    alreadyOff.Add(name);
                }
            }

            return new DraftAttachmentWork(pathsToAdd, removals, alreadyOn, alreadyOff);
        }

        private static Dictionary<string, int> Count(IReadOnlyList<string> names)
        {
            Dictionary<string, int> counts = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            foreach (string name in names)
            {
                if (name == null)
                {
                    continue;
                }

                counts[name] = Lookup(counts, name) + 1;
            }

            return counts;
        }

        private static int Lookup(Dictionary<string, int> counts, string name)
        {
            return counts.TryGetValue(name, out int count) ? count : 0;
        }
    }

    /// <summary>The plan itself: what to attach, what to delete, and what a previous attempt already did.</summary>
    public sealed class DraftAttachmentWork
    {
        public DraftAttachmentWork(
            IReadOnlyList<string> pathsToAdd,
            IReadOnlyList<DraftAttachmentRemoval> removals,
            IReadOnlyList<string> alreadyAttached,
            IReadOnlyList<string> alreadyRemoved)
        {
            PathsToAdd = pathsToAdd;
            Removals = removals;
            AlreadyAttached = alreadyAttached;
            AlreadyRemoved = alreadyRemoved;
        }

        /// <summary>Requested files that still have to be attached, in request order.</summary>
        public IReadOnlyList<string> PathsToAdd { get; }

        /// <summary>Names to delete, with the places at which the draft has them.</summary>
        public IReadOnlyList<DraftAttachmentRemoval> Removals { get; }

        /// <summary>Files asked for that an earlier attempt attached. They are reported as added.</summary>
        public IReadOnlyList<string> AlreadyAttached { get; }

        /// <summary>Names asked for that an earlier attempt removed. They are reported as removed.</summary>
        public IReadOnlyList<string> AlreadyRemoved { get; }
    }
}
