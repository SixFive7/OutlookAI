// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;

namespace OutlookAI.McpServer.Tests;

/// <summary>
/// The registry of the prompts: its keys go by their name below <see cref="PromptStore.KeyPath"/>, the empty one for that key
/// itself, and a read or a write can be made to fail, to reach what the store does then.
/// </summary>
internal sealed class FakePromptRegistry : FakeRegistry
{
    internal bool ThrowOnRead { set => RefusesRead = (_, _) => value ? new InvalidOperationException("fabricated read failure") : null; }

    internal bool ThrowOnWrite { set => RefusesWrite = (_, _) => value ? new InvalidOperationException("fabricated write failure") : null; }

    internal int StringWrites => Writes.Count(w => w.Value is string);

    internal int DwordWrites => Writes.Count(w => w.Value is int);

    internal int TotalWrites => Writes.Count;

    internal void Seed(string subKey, string valueName, object value) => Set(PathOf(subKey), valueName, value);

    internal new bool Has(string subKey, string valueName) => base.Has(PathOf(subKey), valueName);

    internal string? Raw(string subKey, string valueName) => Get(PathOf(subKey), valueName) as string;

    internal IReadOnlyList<string> ListValueNames(string subKey) => ValueNames(PathOf(subKey));

    internal void DeleteValue(string subKey, string valueName) => Unset(PathOf(subKey), valueName);

    private static string PathOf(string subKey) => subKey.Length == 0 ? PromptStore.KeyPath : PromptStore.KeyPath + "\\" + subKey;
}
