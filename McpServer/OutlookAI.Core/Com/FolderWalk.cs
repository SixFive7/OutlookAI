// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Com
{
    /// <summary>One folder a <see cref="FolderWalk"/> came to. It is open only while it is visited.</summary>
    internal sealed class WalkedFolder
    {
        internal WalkedFolder(object folder, OutlookComSession.FolderFacts facts, IReadOnlyList<string> names)
        {
            Folder = folder;
            Facts = facts;
            Names = names;
            Path = string.Join("/", names);
        }

        /// <summary>The folder, which the walk lets go of.</summary>
        internal object Folder { get; }

        /// <summary>What Outlook says of it.</summary>
        internal OutlookComSession.FolderFacts Facts { get; }

        /// <summary>The names from the folder the walk began at, which is not among them, down to this one.</summary>
        internal IReadOnlyList<string> Names { get; }

        /// <summary><see cref="Names"/> to read: a name can hold a <c>/</c> itself.</summary>
        internal string Path { get; }
    }

    /// <summary>
    /// The one walk over Outlook's folders, on Outlook's own thread: each folder before the folders below it. What does not open is
    /// named in <see cref="NotRead"/>, and the walk goes on to the next folder; whoever walks says so in its answer. An Outlook that
    /// went away leaves the walk as an error (<see cref="ComObjects.IsRefusal"/>). What is taken of a folder, and where the walk
    /// ends, is the caller's.
    /// </summary>
    internal sealed class FolderWalk
    {
        private readonly Func<WalkedFolder, bool> _visit;
        private readonly Func<bool>? _mayGoOn;
        private readonly bool _byName;
        private readonly string? _mailbox;

        /// <param name="visit">Takes a folder, and says whether the folders below it are walked too.</param>
        /// <param name="mayGoOn">Asked once before each folder is opened, but not of the one the walk begins at. Null without a bound.</param>
        /// <param name="byName">Whether the folders in one folder are taken by their names, for an answer that is the same each time.</param>
        /// <param name="mailbox">The mailbox's name, for <see cref="NotRead"/>.</param>
        internal FolderWalk(Func<WalkedFolder, bool> visit, Func<bool>? mayGoOn = null, bool byName = false, string? mailbox = null)
        {
            _visit = visit;
            _mayGoOn = mayGoOn;
            _byName = byName;
            _mailbox = mailbox;
        }

        /// <summary>What did not open. The path is the folder's, or its parent's when it did not open so far as to give a name.</summary>
        internal List<ComNotRead> NotRead { get; } = new List<ComNotRead>();

        /// <summary>How many folders were not opened because the walk was not to go on; what is below them is not counted.</summary>
        internal int LeftOut { get; private set; }

        /// <summary>Walks from this folder, which is visited too.</summary>
        internal void From(object top) => Take(() => top, Array.Empty<string>(), isTop: true);

        /// <summary>Walks every folder below this one.</summary>
        internal void Below(object top) => Below(top, Array.Empty<string>());

        private void Below(object folder, IReadOnlyList<string> names)
        {
            if (names.Count >= OutlookComSession.FolderWalkDepthGuard)
            {
                NotRead.Add(new ComNotRead(_mailbox, PathOf(names), "its folders are nested too deep to read"));
                return;
            }

            object? children = null;
            try
            {
                children = ((dynamic)folder).Folders;
                int count = ((dynamic)children!).Count;
                IReadOnlyList<int> places = _byName ? ByName(children!, count) : Enumerable.Range(1, Math.Max(0, count)).ToList();
                for (int i = 0; i < places.Count; i++)
                {
                    if (_mayGoOn != null && !_mayGoOn())
                    {
                        LeftOut += places.Count - i;
                        return;
                    }

                    int place = places[i];
                    Take(() => ((dynamic)children!)[place], names, isTop: false);
                }
            }
            catch (Exception ex) when (ComObjects.IsRefusal(ex))
            {
                AddNotRead(names, "Outlook does not list the folders in it", ex);
            }
            finally
            {
                ComObjects.Release(children);
            }
        }

        private void Take(Func<object?> open, IReadOnlyList<string> above, bool isTop)
        {
            object? folder = null;
            WalkedFolder? found = null;
            try
            {
                folder = open();
                OutlookComSession.FolderFacts facts = OutlookComSession.ReadFolderFacts(folder!);
                found = new WalkedFolder(folder!, facts, isTop ? above : above.Append(facts.Name).ToList());
                if (_visit(found) && facts.HasFolders)
                {
                    Below(folder!, found.Names);
                }
            }
            catch (Exception ex) when (ComObjects.IsRefusal(ex))
            {
                AddNotRead(found?.Names ?? above, isTop || found != null ? "Outlook does not open it" : "Outlook does not open a folder in it", ex);
            }
            finally
            {
                if (!isTop)
                {
                    ComObjects.Release(folder);
                }
            }
        }

        private void AddNotRead(IReadOnlyList<string> names, string what, Exception why)
        {
            NotRead.Add(new ComNotRead(_mailbox, PathOf(names), what + " (" + ComObjects.DescribeFailure(why) + ")"));
        }

        private static string? PathOf(IReadOnlyList<string> names) => names.Count == 0 ? null : string.Join("/", names);

        /// <summary>
        /// The places of the folders in a folder, by name and then by place: Outlook promises no order, and two folders can have one
        /// name. The folders are opened again by their place, because a mailbox on Exchange lets only so many be open at once. One
        /// that does not open here has no name to go by; it is opened again like the others.
        /// </summary>
        private static IReadOnlyList<int> ByName(object children, int count)
        {
            List<(string Name, int Index)> order = new List<(string, int)>();
            for (int i = 1; i <= count; i++)
            {
                object? child = null;
                try
                {
                    child = ((dynamic)children)[i];
                    order.Add((((dynamic)child!).Name as string ?? string.Empty, i));
                }
                catch (Exception ex) when (ComObjects.IsRefusal(ex))
                {
                    order.Add((string.Empty, i));
                }
                finally
                {
                    ComObjects.Release(child);
                }
            }

            order.Sort(OutlookComSession.CompareSiblings);
            return order.Select(o => o.Index).ToList();
        }
    }
}
