// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text;
using OutlookAI.Core.AddIn;

namespace OutlookAI.McpServer.Tests;

/// <summary>
/// An Outlook profile in a <see cref="FakeRegistry"/>, as far as an account's own offline settings go: the sections with their
/// values. No test writes the profile of the PC it runs on.
/// </summary>
internal sealed class FakeProfile
{
    internal FakeProfile(string name = "Outlook", FakeRegistry? registry = null)
    {
        Name = name;
        Registry = registry ?? new FakeRegistry();
        Func<string, string, Exception?> others = Registry.RefusesWrite;
        Registry.RefusesWrite = (key, value) => others(key, value) ?? (IsOfThis(key) && (Refused.Contains(value) || Writes.Count >= RefusedFromWrite)
            ? new UnauthorizedAccessException("Access to the registry key is denied.")
            : null);
    }

    public string Name { get; }

    /// <summary>Where it stands. Several profiles can stand in one.</summary>
    public FakeRegistry Registry { get; }

    /// <summary>Every write in this profile that was tried, as "key\value=bytes".</summary>
    public IReadOnlyList<string> Writes => Registry.Writes.Where(w => IsOfThis(w.Key))
        .Select(w => w.Key + "\\" + w.Name + "=" + Convert.ToHexString((byte[])w.Value)).ToList();

    /// <summary>Value names a write of throws, as Windows would refuse it.</summary>
    public HashSet<string> Refused { get; } = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>Every write from this one on throws; null for none. The first is 1.</summary>
    public int? RefusedFromWrite { get; set; }

    public string Add(string section, params (string Name, object Value)[] values)
    {
        string key = OutlookProfileRegistry.ProfileKeyPath(Name) + "\\" + section;
        Registry.MakeKey(key);
        foreach ((string name, object value) in values)
            Registry.Set(key, name, value);
        return key;
    }

    /// <summary>
    /// An Exchange account that keeps so much of its mail. The flags are those of an account with Cached Exchange Mode and its
    /// shared folders on.
    /// </summary>
    public string AddAccount(string address, int months, int days = 0, int flags = 0x984)
    {
        return Add("account of " + address, ("00036649", Long(months)), ("0003665a", Long(days)), ("00036601", Long(flags)), ("001f3001", Unicode(address)));
    }

    public byte[]? GetBytes(string key, string name) => Registry.Get(key, name) as byte[];

    /// <summary>An account's period as it stands there: months and days.</summary>
    public (int? Months, int? Days) PeriodOf(string key)
    {
        return (AccountCachedMode.DecodeLong(GetBytes(key, "00036649")), AccountCachedMode.DecodeLong(GetBytes(key, "0003665a")));
    }

    public IReadOnlyList<ProfileRegistryEntry> ReadSections() => AccountCachedMode.ReadSections(Registry, Name);

    /// <summary>A number as the profile stores it.</summary>
    internal static byte[] Long(int value) => BitConverter.GetBytes(value);

    /// <summary>A text as the profile stores it.</summary>
    internal static byte[] Unicode(string text) => Encoding.Unicode.GetBytes(text + "\0");

    private bool IsOfThis(string key) => key.StartsWith(OutlookProfileRegistry.ProfileKeyPath(Name) + "\\", StringComparison.OrdinalIgnoreCase);
}
