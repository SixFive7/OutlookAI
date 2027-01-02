// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Security;

using OutlookAI.Core.AddIn;

namespace OutlookAI.McpServer.Tests;

/// <summary>
/// The registry in memory, by the rules of the real one: names of keys and values count in any case, a write makes its key, and
/// one delete of several finds the value. A read, a write or a delete can be refused, as Windows does it.
/// </summary>
internal class FakeRegistry : IWindowsRegistry
{
    private readonly Dictionary<string, Dictionary<string, object>> _user = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, Dictionary<string, object>> _machine = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>What a read of this key and value is answered with; null lets it through. The value is empty where the names of a key are asked for.</summary>
    public Func<string, string, Exception?> RefusesRead { get; set; } = (_, _) => null;

    /// <summary>The same for a write and a delete.</summary>
    public Func<string, string, Exception?> RefusesWrite { get; set; } = (_, _) => null;

    /// <summary>Key prefixes a write or delete under throws <see cref="UnauthorizedAccessException"/>, as HKCU\Software\Policies does without administrator rights.</summary>
    public List<string> DeniedPrefixes { get; } = new();

    /// <summary>Key prefixes a write or delete under throws <see cref="SecurityException"/>, the other way .NET says that access is denied.</summary>
    public List<string> SecurityDeniedPrefixes { get; } = new();

    /// <summary>Key prefixes a write or delete under throws <see cref="IOException"/>: any other failure.</summary>
    public List<string> BrokenPrefixes { get; } = new();

    /// <summary>Value names a write or delete of throws <see cref="IOException"/>.</summary>
    public HashSet<string> BrokenValueNames { get; } = new(StringComparer.Ordinal);

    /// <summary>When set, a write is taken and changes nothing: one that silently did not happen.</summary>
    public bool DropsWrites { get; set; }

    /// <summary>Runs before every write and delete that Windows lets through.</summary>
    public Action? BeforeWrite { get; set; }

    /// <summary>Every write attempted, in order, refused ones included.</summary>
    public List<(string Key, string Name, object Value)> Writes { get; } = new();

    /// <summary>Every delete attempted, in order, refused ones included.</summary>
    public List<(string Key, string Name)> Deletes { get; } = new();

    /// <summary><see cref="Writes"/> as "key\value".</summary>
    public IReadOnlyList<string> WriteAttempts => Writes.Select(w => Address(w.Key, w.Name)).ToList();

    /// <summary><see cref="Deletes"/> as "key\value".</summary>
    public IReadOnlyList<string> DeleteAttempts => Deletes.Select(d => Address(d.Key, d.Name)).ToList();

    /// <summary>Sets a value as something outside the code under test would: no refusal, no record.</summary>
    public void Set(string keyPath, string valueName, object value) => KeyIn(_user, keyPath)[valueName] = value;

    /// <summary>The same in the machine's part.</summary>
    public void SetMachine(string keyPath, string valueName, object value) => KeyIn(_machine, keyPath)[valueName] = value;

    /// <summary>Takes over what stands in another one.</summary>
    public FakeRegistry With(FakeRegistry other)
    {
        foreach ((var from, var to) in new[] { (other._user, _user), (other._machine, _machine) })
        {
            foreach ((string keyPath, Dictionary<string, object> values) in from)
            {
                foreach ((string valueName, object value) in values)
                {
                    KeyIn(to, keyPath)[valueName] = value;
                }
            }
        }

        return this;
    }

    /// <summary>Makes a key that can stay empty.</summary>
    public void MakeKey(string keyPath) => KeyIn(_user, keyPath);

    /// <summary>Removes a value as something outside the code under test would: no refusal, no record.</summary>
    public void Unset(string keyPath, string valueName) => _user.GetValueOrDefault(keyPath)?.Remove(valueName);

    public object? Get(string keyPath, string valueName) => _user.GetValueOrDefault(keyPath)?.GetValueOrDefault(valueName);

    public bool Has(string keyPath, string valueName) => Get(keyPath, valueName) != null;

    /// <summary>Every value under a key prefix, as "key\value".</summary>
    public List<string> AddressesUnder(string keyPrefix) =>
        _user.Where(k => IsAtOrBelow(k.Key, keyPrefix)).SelectMany(k => k.Value.Keys.Select(name => Address(k.Key, name))).ToList();

    public object? Read(string keyPath, string valueName)
    {
        lock (_user)
        {
            ThrowIf(RefusesRead(keyPath, valueName));
            return Get(keyPath, valueName);
        }
    }

    public object? ReadMachine(string keyPath, string valueName)
    {
        ThrowIf(RefusesRead(keyPath, valueName));
        return _machine.GetValueOrDefault(keyPath)?.GetValueOrDefault(valueName);
    }

    public void Write(string keyPath, string valueName, object value)
    {
        lock (_user)
        {
            Writes.Add((keyPath, valueName, value));
            LetThrough(keyPath, valueName);
            Dictionary<string, object> key = KeyIn(_user, keyPath);
            if (!DropsWrites)
            {
                key[valueName] = value;
            }
        }
    }

    public bool WriteInExistingKey(string keyPath, string valueName, object value)
    {
        lock (_user)
        {
            if (!_user.Keys.Any(k => IsAtOrBelow(k, keyPath)))
            {
                Writes.Add((keyPath, valueName, value));
                return false;
            }

            Write(keyPath, valueName, value);
            return true;
        }
    }

    public bool Delete(string keyPath, string valueName)
    {
        lock (_user)
        {
            Deletes.Add((keyPath, valueName));
            LetThrough(keyPath, valueName);
            return _user.GetValueOrDefault(keyPath)?.Remove(valueName) == true;
        }
    }

    public IReadOnlyList<string> ValueNames(string keyPath)
    {
        lock (_user)
        {
            ThrowIf(RefusesRead(keyPath, string.Empty));
            return _user.GetValueOrDefault(keyPath)?.Keys.ToArray() ?? Array.Empty<string>();
        }
    }

    public IReadOnlyList<string> KeyNames(string keyPath)
    {
        lock (_user)
        {
            ThrowIf(RefusesRead(keyPath, string.Empty));
            return _user.Keys.Where(k => IsAtOrBelow(k, keyPath) && k.Length > keyPath.Length)
                .Select(k => k.Substring(keyPath.Length + 1).Split('\\')[0])
                .Distinct(StringComparer.OrdinalIgnoreCase).Order(StringComparer.OrdinalIgnoreCase).ToArray();
        }
    }

    private void LetThrough(string keyPath, string valueName)
    {
        ThrowIf(RefusesWrite(keyPath, valueName));
        if (DeniedPrefixes.Any(p => keyPath.StartsWith(p, StringComparison.OrdinalIgnoreCase)))
            throw new UnauthorizedAccessException("Access to the registry key 'HKEY_CURRENT_USER\\" + keyPath + "' is denied.");
        if (SecurityDeniedPrefixes.Any(p => keyPath.StartsWith(p, StringComparison.OrdinalIgnoreCase)))
            throw new SecurityException("Requested registry access is not allowed.");
        if (BrokenPrefixes.Any(p => keyPath.StartsWith(p, StringComparison.OrdinalIgnoreCase)) || BrokenValueNames.Contains(valueName))
            throw new IOException("The device is not ready.");
        BeforeWrite?.Invoke();
    }

    private static void ThrowIf(Exception? refusal)
    {
        if (refusal != null)
        {
            throw refusal;
        }
    }

    private static Dictionary<string, object> KeyIn(Dictionary<string, Dictionary<string, object>> part, string keyPath)
    {
        if (!part.TryGetValue(keyPath, out Dictionary<string, object>? key))
        {
            part[keyPath] = key = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
        }

        return key;
    }

    private static string Address(string keyPath, string valueName) => keyPath + "\\" + valueName;

    private static bool IsAtOrBelow(string keyPath, string above) =>
        keyPath.StartsWith(above, StringComparison.OrdinalIgnoreCase) && (keyPath.Length == above.Length || keyPath[above.Length] == '\\');
}
