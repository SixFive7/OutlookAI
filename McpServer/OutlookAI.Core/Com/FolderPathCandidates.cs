// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// Every folder at a path of folder names. Two folders of one name can sit side by side (an Exchange mailbox can have two
    /// <c>Conversation Action Settings</c> at its top). The search index has one path for both, and <c>Folders[name]</c> gives
    /// the first, so a mail in the second is only found by reading the name of every folder and looking in each that has it.
    /// </summary>
    public static class FolderPathCandidates
    {
        /// <summary>The most folders kept at any level, and so returned: a bound for a folder tree gone wrong.</summary>
        public const int MaxCandidates = 16;

        /// <summary>
        /// The folders at <paramref name="path"/> below <paramref name="root"/>, in the order their parents list them. Empty when
        /// a name is not there, and for an empty path. <paramref name="childrenOf"/> lists the folders in a folder with their
        /// names; one without a name never matches. Every folder it gives that is not returned goes to <paramref name="release"/>
        /// once. The root and the folders returned are the caller's.
        /// </summary>
        public static IReadOnlyList<TFolder> FindAll<TFolder>(
            TFolder root,
            IReadOnlyList<string> path,
            Func<TFolder, IReadOnlyList<(string? Name, TFolder Folder)>> childrenOf,
            Action<TFolder> release,
            int cap = MaxCandidates)
            where TFolder : class
        {
            if (root == null)
            {
                throw new ArgumentNullException(nameof(root));
            }

            if (path == null)
            {
                throw new ArgumentNullException(nameof(path));
            }

            if (childrenOf == null)
            {
                throw new ArgumentNullException(nameof(childrenOf));
            }

            if (release == null)
            {
                throw new ArgumentNullException(nameof(release));
            }

            if (cap < 1)
            {
                throw new ArgumentOutOfRangeException(nameof(cap));
            }

            if (path.Count == 0)
            {
                return Array.Empty<TFolder>();
            }

            List<TFolder> level = new List<TFolder> { root };
            foreach (string segment in path)
            {
                List<TFolder> next = new List<TFolder>();
                for (int p = 0; p < level.Count; p++)
                {
                    TFolder parent = level[p];
                    IReadOnlyList<(string? Name, TFolder Folder)> children;
                    try
                    {
                        children = childrenOf(parent);
                    }
                    catch
                    {
                        // The parents not listed yet and the folders kept for the next level are released too.
                        for (int rest = p + 1; rest < level.Count; rest++)
                        {
                            ReleaseUnlessRoot(level[rest], root, release);
                        }

                        foreach (TFolder kept in next)
                        {
                            release(kept);
                        }

                        throw;
                    }
                    finally
                    {
                        ReleaseUnlessRoot(parent, root, release);
                    }

                    foreach ((string? name, TFolder child) in children)
                    {
                        if (next.Count < cap && NameMatches(name, segment))
                        {
                            next.Add(child);
                        }
                        else
                        {
                            release(child);
                        }
                    }
                }

                level = next;
                if (level.Count == 0)
                {
                    break;
                }
            }

            return level;
        }

        private static void ReleaseUnlessRoot<TFolder>(TFolder folder, TFolder root, Action<TFolder> release)
            where TFolder : class
        {
            if (!ReferenceEquals(folder, root))
            {
                release(folder);
            }
        }

        /// <summary>
        /// Whether a folder's own name is the path's name, upper and lower case alike, as Outlook does when it refuses a second
        /// folder of one name.
        /// </summary>
        public static bool NameMatches(string? folderName, string? pathName)
        {
            return folderName != null && pathName != null
                && string.Equals(folderName, pathName, StringComparison.OrdinalIgnoreCase);
        }
    }
}
