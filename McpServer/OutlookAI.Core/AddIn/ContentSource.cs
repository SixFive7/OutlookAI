// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.IO;
using System.Security.Cryptography;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// The bytes of a picture or a file: in memory, or in a file on disk that is read, a piece at a time, whenever somebody
    /// needs them. The add-in runs inside Outlook, which may be a 32-bit program, so a large attachment is never held whole.
    /// Only ever read.
    /// </summary>
    public sealed class ContentSource
    {
        private readonly byte[]? _bytes;
        private readonly string _path = "";
        private string? _hash;

        private ContentSource(byte[] bytes)
        {
            _bytes = bytes;
            Length = bytes.Length;
        }

        private ContentSource(string path, long length)
        {
            _path = path;
            Length = length;
        }

        /// <summary>Bytes in memory.</summary>
        public static ContentSource Of(byte[] bytes)
        {
            return new ContentSource(bytes ?? throw new ArgumentNullException(nameof(bytes)));
        }

        /// <summary>A file on disk, which has to stay there as long as this is used.</summary>
        /// <exception cref="ContentUnreadableException">There is no such file, or it cannot be read.</exception>
        public static ContentSource OfFile(string path)
        {
            using (Stream file = OpenFile(path))
                return new ContentSource(path, file.Length);
        }

        /// <summary>How many bytes there are.</summary>
        public long Length { get; }

        /// <summary>Opens it for reading, from the start.</summary>
        /// <exception cref="ContentUnreadableException">The file cannot be read any more.</exception>
        public Stream Open()
        {
            return _bytes != null ? new MemoryStream(_bytes, writable: false) : OpenFile(_path);
        }

        /// <summary>The first bytes, at most <paramref name="count"/>.</summary>
        public byte[] Start(int count)
        {
            return Part(0, count);
        }

        /// <summary>The bytes from <paramref name="offset"/> on, at most <paramref name="count"/>.</summary>
        internal byte[] Part(long offset, int count)
        {
            using (Stream stream = Open())
            {
                stream.Position = offset;
                return Read(stream, (int)Math.Min(count, Length - offset));
            }
        }

        /// <summary>All of it, for what cannot work on a stream; the caller has looked at <see cref="Length"/>.</summary>
        public byte[] ToArray()
        {
            return _bytes ?? Start(checked((int)Length));
        }

        /// <summary>Its SHA-256: the same for the same content, whatever its name.</summary>
        public string Hash()
        {
            if (_hash == null)
            {
                using (Stream stream = Open())
                using (SHA256 sha = SHA256.Create())
                    _hash = Hex.Lower(Reading(() => sha.ComputeHash(stream)));
            }

            return _hash;
        }

        /// <summary>Runs something that reads, and says it when that is what fails.</summary>
        internal static T Reading<T>(Func<T> read)
        {
            try
            {
                return read();
            }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
            {
                throw new ContentUnreadableException(ex);
            }
        }

        private static byte[] Read(Stream stream, int count)
        {
            var bytes = new byte[count];
            int have = 0;
            while (have < count)
            {
                int more = Reading(() => stream.Read(bytes, have, count - have));
                if (more == 0)
                    break;
                have += more;
            }

            if (have < count)
                Array.Resize(ref bytes, have);
            return bytes;
        }

        private static Stream OpenFile(string path)
        {
            return Reading(() => (Stream)new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete));
        }
    }

    /// <summary>A picture or a file of the draft could not be read.</summary>
    public sealed class ContentUnreadableException : Exception
    {
        internal ContentUnreadableException(Exception inner)
            : base("A picture or an attachment of the draft could not be read: " + inner.Message, inner)
        {
        }
    }
}
