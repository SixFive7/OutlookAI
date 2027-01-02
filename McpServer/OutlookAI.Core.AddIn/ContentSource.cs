// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.IO;

namespace OutlookAI.Core.AddIn
{
    /// <summary>The bytes of a picture or a file. Only ever read.</summary>
    public sealed class ContentSource
    {
        private readonly byte[] _bytes;
        private string? _hash;

        private ContentSource(byte[] bytes)
        {
            _bytes = bytes;
        }

        public static ContentSource Of(byte[] bytes)
        {
            return new ContentSource(bytes ?? throw new ArgumentNullException(nameof(bytes)));
        }

        public long Length => _bytes.Length;

        /// <summary>Opens it for reading, from the start.</summary>
        public Stream Open()
        {
            return new MemoryStream(_bytes, writable: false);
        }

        /// <summary>The first bytes, at most <paramref name="count"/>.</summary>
        public byte[] Start(int count)
        {
            return Part(0, count);
        }

        /// <summary>The bytes from <paramref name="offset"/> on, at most <paramref name="count"/>.</summary>
        internal byte[] Part(long offset, int count)
        {
            var part = new byte[Math.Min(count, Length - offset)];
            Array.Copy(_bytes, offset, part, 0, part.Length);
            return part;
        }

        /// <summary>All of it, for what cannot work on a stream.</summary>
        public byte[] ToArray()
        {
            return _bytes;
        }

        /// <summary>Its SHA-256: the same for the same content, whatever its name.</summary>
        public string Hash()
        {
            return _hash ?? (_hash = Hex.Sha256Lower(_bytes));
        }
    }
}
