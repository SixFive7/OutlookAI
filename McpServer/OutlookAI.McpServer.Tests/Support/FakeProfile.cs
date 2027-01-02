// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text;
using OutlookAI.Core.AddIn;

namespace OutlookAI.McpServer.Tests;

/// <summary>
/// An Outlook profile in memory, as far as an account's own offline settings go: the sections with their values. No test writes
/// the profile of the PC it runs on.
/// </summary>
internal sealed class FakeProfile : IProfileSectionRegistry
{
    private const string ProfileRoot = @"Software\Microsoft\Office\16.0\Outlook\Profiles\Outlook\";

    private readonly Dictionary<string, Dictionary<string, object?>> _sections = new(StringComparer.OrdinalIgnoreCase);

    public List<string> Writes { get; } = new();

    /// <summary>Value names a write of throws, as Windows would refuse it.</summary>
    public HashSet<string> Refused { get; } = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>Every write from this one on throws; null for none. The first is 1.</summary>
    public int? RefusedFromWrite { get; set; }

    /// <summary>When set, writes are accepted and silently dropped.</summary>
    public bool DropsWrites { get; set; }

    public string Add(string section, params (string Name, object? Value)[] values)
    {
        string key = ProfileRoot + section;
        var map = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);
        foreach ((string name, object? value) in values)
            map[name] = value;
        _sections[key] = map;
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

    public byte[]? GetBytes(string key, string name) => _sections[key].TryGetValue(name, out object? v) ? v as byte[] : null;

    /// <summary>An account's period as it stands there: months and days.</summary>
    public (int? Months, int? Days) PeriodOf(string key)
    {
        return (AccountCachedMode.DecodeLong(GetBytes(key, "00036649")), AccountCachedMode.DecodeLong(GetBytes(key, "0003665a")));
    }

    public IReadOnlyList<ProfileRegistryEntry> ReadSections() =>
        _sections.Select(s => new ProfileRegistryEntry(s.Key, new Dictionary<string, object?>(s.Value, StringComparer.OrdinalIgnoreCase))).ToList();

    public void SetBinary(string key, string valueName, byte[] value)
    {
        Writes.Add(key + "\\" + valueName + "=" + Convert.ToHexString(value));
        if (Refused.Contains(valueName) || Writes.Count >= RefusedFromWrite)
            throw new UnauthorizedAccessException("Access to the registry key is denied.");
        if (!_sections.ContainsKey(key))
            throw new InvalidOperationException("The profile section no longer exists: " + key);
        if (!DropsWrites)
            _sections[key][valueName] = value;
    }

    /// <summary>A number as the profile stores it.</summary>
    internal static byte[] Long(int value) => BitConverter.GetBytes(value);

    /// <summary>A text as the profile stores it.</summary>
    internal static byte[] Unicode(string text) => Encoding.Unicode.GetBytes(text + "\0");
}
