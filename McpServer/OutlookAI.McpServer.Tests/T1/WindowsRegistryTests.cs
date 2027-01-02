// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.RegularExpressions;
using Microsoft.Win32;
using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The one way OutlookAI has into the registry, against a key of its own in the real one: the type each value is stored with,
/// what is given for what is not there, that <see cref="QuietRegistry"/> keeps a refusal to itself, and that nothing else of
/// the product opens a key.
/// </summary>
public sealed class WindowsRegistryTests : IDisposable
{
    private readonly string _key = @"Software\OutlookAI-WindowsRegistryTests-" + Guid.NewGuid().ToString("N");

    private static IWindowsRegistry Live => WindowsRegistry.Live;

    public void Dispose() => Registry.CurrentUser.DeleteSubKeyTree(_key, throwOnMissingSubKey: false);

    [Fact]
    public void EachValueIsStoredWithItsOwnType_AndComesBackAsItWas()
    {
        foreach ((string name, object value, RegistryValueKind kind) in new (string, object, RegistryValueKind)[]
        {
            ("number", -7, RegistryValueKind.DWord),
            ("text", "%PATH%", RegistryValueKind.String),
            ("lines", new[] { "one", "two" }, RegistryValueKind.MultiString),
            ("bytes", new byte[] { 0, 1, 255 }, RegistryValueKind.Binary),
        })
        {
            Live.Write(_key, name, value);
            using RegistryKey key = Registry.CurrentUser.OpenSubKey(_key)!;
            Assert.Equal(kind, key.GetValueKind(name));
            Assert.Equal(value, Live.Read(_key, name));
        }

        Assert.Throws<ArgumentException>(() => Live.Write(_key, "long", 7L));
        Assert.Equal(new[] { "bytes", "lines", "number", "text" }, Live.ValueNames(_key).Order(StringComparer.Ordinal));
        Assert.Equal((-7, null, "%PATH%", null), (Live.TryReadNumber(_key, "number"), Live.TryReadNumber(_key, "text"), Live.TryReadText(_key, "text"), Live.TryReadText(_key, "number")));
    }

    [Fact]
    public void WhatIsNotThere_IsNoRefusal()
    {
        Assert.Null(Live.Read(_key, "value"));
        Assert.Empty(Live.ValueNames(_key));
        Assert.Empty(Live.KeyNames(_key));
        Assert.False(Live.Delete(_key, "value"));

        // A key of Outlook's is never made here.
        Assert.False(Live.WriteInExistingKey(_key, "value", "x"));
        using (RegistryKey? key = Registry.CurrentUser.OpenSubKey(_key))
        {
            Assert.Null(key);
        }

        Live.Write(_key + @"\below", "value", "x");
        Assert.Equal(new[] { "below" }, Live.KeyNames(_key));
        Assert.Null(Live.Read(_key + @"\below", "other"));
        Assert.True(Live.WriteInExistingKey(_key + @"\below", "value", "y"));
        Assert.Equal("y", Live.Read(_key + @"\below", "value"));
        Assert.Equal((true, false), (Live.Delete(_key + @"\below", "value"), Live.Delete(_key + @"\below", "value")));
    }

    /// <summary>
    /// While the uninstaller has the settings set aside, an Outlook that is open may not say that it saved one: what it writes under the
    /// key's own name goes with the uninstaller's list. Both the kept key and setup's mutex count. An uninstall that was broken off
    /// leaves the first and not the second, and the next setup adds what was written since to what was kept.
    /// </summary>
    [Fact]
    public void NoSettingIsWrittenWhileTheUninstallerHasThemSetAside()
    {
        string settings = _key + @"\Own", kept = _key + @"\Own.Kept", mutexName = "OutlookAI-WindowsRegistryTests-" + Guid.NewGuid().ToString("N");
        var registry = new WindowsRegistry(settings, kept, mutexName);
        registry.Write(settings + @"\Prompts", "text", "before");
        registry.Write(kept + @"\Prompts", "text", "x");
        registry.Write(settings + @"\Prompts", "text", "broken off");

        using (new Mutex(false, mutexName))
        {
            foreach (string key in new[] { settings, (settings + @"\Prompts").ToUpperInvariant() })
            {
                Assert.Throws<IOException>(() => registry.Write(key, "text", "lost"));
                Assert.Throws<IOException>(() => registry.Delete(key, "text"));
                Assert.Equal((false, false), (registry.TryWrite(key, "text", "lost"), registry.TryDelete(key, "text")));
            }

            registry.Write(_key + @"\OwnOther", "text", "somebody else's");
            Registry.CurrentUser.DeleteSubKeyTree(kept);
            registry.Write(settings, "text", "back in its place");
        }

        Assert.Equal(("broken off", "back in its place"), (registry.Read(settings + @"\Prompts", "text"), registry.Read(settings, "text")));
    }

    [Fact]
    public void TheMachinesPart_IsReadAs64BitProgramsSeeIt()
    {
        Assert.IsType<string>(Live.ReadMachine(@"SOFTWARE\Microsoft\Windows NT\CurrentVersion", "CurrentBuild"));
        Assert.Null(Live.ReadMachine(@"SOFTWARE\OutlookAI-no-such-key", "value"));
    }

    [Fact]
    public void ARefusal_IsNothingToTheQuietCalls_AndAnErrorToTheOthers()
    {
        FakeRegistry registry = new();
        registry.Set(_key, "value", "x");
        registry.RefusesRead = registry.RefusesWrite = (_, _) => new UnauthorizedAccessException("Access is denied.");

        Assert.Throws<UnauthorizedAccessException>(() => registry.Read(_key, "value"));
        Assert.Throws<UnauthorizedAccessException>(() => registry.Write(_key, "value", "y"));
        Assert.Null(registry.TryRead(_key, "value"));
        Assert.Null(registry.TryReadMachine(_key, "value"));
        Assert.Empty(registry.TryValueNames(_key));
        Assert.False(registry.TryWrite(_key, "value", "y"));
        Assert.False(registry.TryDelete(_key, "value"));

        registry.RefusesRead = registry.RefusesWrite = (_, _) => null;
        Assert.True(registry.TryWrite(_key, "value", "y"));
        Assert.Equal("y", registry.TryReadText(_key, "value"));
        Assert.True(registry.TryDelete(_key, "value"));
        Assert.True(registry.TryDelete(_key, "value"));
    }
    [Fact]
    public void NothingElseInTheProduct_OpensAKey()
    {
        string root = RepoPaths.RepoRoot();
        string[] neverShipped = { "OutlookAI.McpServer.Tests", "OutlookAI.RemediationTools", "OutlookAI.AuditLogStress" };
        IEnumerable<string> product = Directory.EnumerateFiles(root, "*.cs")
            .Concat(new[] { "Services", "TaskPane" }
                .Concat(Directory.EnumerateDirectories(Path.Combine(root, "McpServer")).Where(d => !neverShipped.Contains(Path.GetFileName(d))))
                .SelectMany(folder => Directory.EnumerateFiles(Path.Combine(root, folder), "*.cs", SearchOption.AllDirectories)))
            .Where(file => !file.Contains(@"\obj\", StringComparison.Ordinal));
        string[] doors = product.Where(file => OpensAKey.IsMatch(File.ReadAllText(file))).Select(file => Path.GetFileName(file)).ToArray();

        Assert.Equal(new[] { "WindowsRegistry.cs" }, doors);
    }

    // RegistryKey is every way in by .NET, and the two others are Windows' own. ThemeService only waits for a change of a key.
    private static readonly Regex OpensAKey = new(@"\bRegistryKey\b(?!\s*=>)|\bRegistry\.(CurrentUser|LocalMachine|ClassesRoot|Users|GetValue|SetValue)\b|\bReg(Get|Query|Set|Delete)\w*Value", RegexOptions.CultureInvariant);
}
