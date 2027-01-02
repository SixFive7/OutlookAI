// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Collections;

namespace OutlookAI.McpServer.Tests;

/// <summary>A list that counts how often it was gone through, for what may not be read twice.</summary>
internal sealed class CountedList<T> : IReadOnlyList<T>
{
    private readonly T[] _items;

    internal CountedList(params T[] items) => _items = items;

    internal int TimesRead { get; private set; }

    public int Count => _items.Length;

    public T this[int index] => _items[index];

    public IEnumerator<T> GetEnumerator()
    {
        TimesRead++;
        return ((IEnumerable<T>)_items).GetEnumerator();
    }

    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
}
