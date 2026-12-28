using System;
using System.Collections.Generic;
using System.Linq;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// A picture, another object or an attachment as it was read from a draft on Outlook's own thread, before anything was
    /// made of it: <see cref="Make"/> does that later, on another. Immutable.
    /// </summary>
    public sealed class DraftSource
    {
        private readonly VisiblePart _visible;
        private readonly long _size;
        private readonly string _what;
        private readonly string _why;

        private DraftSource(string name, bool inText, ContentSource? content, VisiblePart visible, long size, string what, string why)
        {
            Name = name;
            InText = inText;
            Content = content;
            _visible = visible;
            _size = size;
            _what = what;
            _why = why;
        }

        /// <summary>What the draft's text calls it, "picture:1", or the attachment's file name.</summary>
        public string Name { get; }

        /// <summary>Whether it stands in the text.</summary>
        public bool InText { get; }

        /// <summary>The bytes of it; null when Outlook gives none, or when only the name goes.</summary>
        public ContentSource? Content { get; }

        /// <summary>Something in the text, by the picture that the draft shows of it.</summary>
        /// <param name="name">Its name.</param>
        /// <param name="what">What it is, in one word: "picture", "chart".</param>
        /// <param name="picture">The picture.</param>
        /// <param name="visible">The part of it that shows.</param>
        public static DraftSource Object(string name, string what, ContentSource picture, VisiblePart visible)
        {
            return new DraftSource(name, true, picture ?? throw new ArgumentNullException(nameof(picture)), visible, picture.Length, what, "");
        }

        /// <summary>An attachment.</summary>
        public static DraftSource Attachment(string name, ContentSource file)
        {
            return new DraftSource(name, false, file ?? throw new ArgumentNullException(nameof(file)), VisiblePart.All, file.Length, "", "");
        }

        /// <summary>One of which only the name goes.</summary>
        /// <param name="name">Its name.</param>
        /// <param name="inText">Whether it stands in the text.</param>
        /// <param name="size">Its size in bytes, or 0 when that is not known.</param>
        /// <param name="what">What it is: "mail".</param>
        /// <param name="why">Why only its name goes, in a few words.</param>
        public static DraftSource ByName(string name, bool inText, long size, string what, string why)
        {
            return new DraftSource(name, inText, null, VisiblePart.All, size, what, why);
        }

        /// <summary>The same one under another name.</summary>
        internal DraftSource Named(string name)
        {
            return name == Name ? this : new DraftSource(name, InText, Content, _visible, _size, _what, _why);
        }

        /// <summary>Makes of it what goes to Claude. Drawing and unpacking take time, so never on Outlook's thread.</summary>
        internal DraftFile Make(DraftFileReader reader)
        {
            return Content == null ? reader.NameOnly(Name, InText, _size, _what, _why)
                : InText ? reader.Object(Name, _what, Content, _visible)
                : reader.Attachment(Name, Content);
        }

        /// <summary>
        /// Whether two lists hold the same: the same pictures, whatever number each has now, and the same files by the same
        /// names, in any order. Null stands for "not asked about", which is no difference.
        /// </summary>
        internal static bool AreTheSame(IReadOnlyList<DraftSource>? one, IReadOnlyList<DraftSource>? other)
        {
            if (one == null || other == null)
                return true;
            // What was not read again is the same object, which saves reading its bytes for a comparison.
            var rest = other.ToList();
            var changed = new List<DraftSource>();
            foreach (DraftSource source in one)
            {
                int at = rest.FindIndex(source.IsWhat);
                if (at < 0)
                    changed.Add(source);
                else
                    rest.RemoveAt(at);
            }

            return changed.Count == rest.Count && Identities(changed).SequenceEqual(Identities(rest), StringComparer.Ordinal);
        }

        private static IEnumerable<string> Identities(IEnumerable<DraftSource> sources)
        {
            return sources.Select(source => source.Identity()).OrderBy(identity => identity, StringComparer.Ordinal);
        }

        private bool IsWhat(DraftSource other)
        {
            return Content != null && ReferenceEquals(Content, other.Content) && _visible.Equals(other._visible) && (InText || Name == other.Name);
        }

        private string Identity()
        {
            string name = InText && Content != null ? "" : Name;
            string content;
            try
            {
                content = Content == null ? _size + " " + _why : Content.Hash();
            }
            catch (ContentUnreadableException)
            {
                content = "?";
            }

            return name + "\n" + content + "\n" + _visible.Left + " " + _visible.Top + " " + _visible.Width + " " + _visible.Height;
        }
    }
}
