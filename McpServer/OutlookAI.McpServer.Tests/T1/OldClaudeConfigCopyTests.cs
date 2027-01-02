// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The copy of Claude Code's configuration that OutlookAI 3.1.0.325 left in the user's folder goes, that one file and nothing
/// beside it, and a delete that fails stops nothing. In scratch folders only: no test asks for the real user folder. When a
/// pass may do it is <see cref="McpClientReconcilerTests"/>'s.
/// </summary>
public sealed class OldClaudeConfigCopyTests : IDisposable
{
    // Under the working directory, so that the same folder has a relative name too.
    private readonly string _name = "old-claude-copy-" + Guid.NewGuid().ToString("N");

    private readonly string _user;

    private readonly string _copy;

    public OldClaudeConfigCopyTests()
    {
        _user = Directory.CreateDirectory(_name).FullName;
        _copy = Path.Combine(_user, ".claude.json.outlookai-backup");
    }

    public void Dispose()
    {
        try { Directory.Delete(_user, true); }
        catch (IOException) { }
    }

    private string[] Left() => Directory.EnumerateFileSystemEntries(_user, "*", SearchOption.AllDirectories).Select(p => Path.GetRelativePath(_user, p)).OrderBy(p => p, StringComparer.Ordinal).ToArray();

    [Fact]
    public void ThatOneFileGoes_AndEveryFileBesideItStays()
    {
        string[] others =
        {
            ".claude.json", ".claude.json.backup", ".claude.json.outlookai-backup.old", ".mcp.json.outlookai-backup", "claude.json.outlookai-backup",
            @".claude\.claude.json.outlookai-backup",
        };
        string claude = Directory.CreateDirectory(Path.Combine(_user, ".claude")).Name;
        foreach (string other in others)
            File.WriteAllText(Path.Combine(_user, other), other);
        File.WriteAllText(_copy, "{}");

        OldClaudeConfigCopy.DeleteFrom(_user);
        string[] left = Left();
        OldClaudeConfigCopy.DeleteFrom(_user);

        Assert.Equal(others.Append(claude).OrderBy(p => p, StringComparer.Ordinal), left);
        Assert.Equal(left, Left());
        Assert.All(others, other => Assert.Equal(other, File.ReadAllText(Path.Combine(_user, other))));
    }

    [Fact]
    public void OneThatCannotBeDeletedStays_AndTheNextTimeItGoes()
    {
        File.WriteAllText(_copy, "{}");
        using (new FileStream(_copy, FileMode.Open, FileAccess.Read, FileShare.None))
            OldClaudeConfigCopy.DeleteFrom(_user);
        bool held = File.Exists(_copy);
        File.SetAttributes(_copy, FileAttributes.ReadOnly);
        OldClaudeConfigCopy.DeleteFrom(_user);
        bool readOnly = File.Exists(_copy);
        File.SetAttributes(_copy, FileAttributes.Normal);

        OldClaudeConfigCopy.DeleteFrom(_user);

        Assert.Equal((true, true, false), (held, readOnly, File.Exists(_copy)));
    }

    [Fact]
    public void AFolderOfThatNameIsNotTheCopy()
    {
        Directory.CreateDirectory(_copy);

        OldClaudeConfigCopy.DeleteFrom(_user);

        Assert.True(Directory.Exists(_copy));
    }

    /// <summary>Windows gives an empty name for a folder it does not know: then nothing is looked up in the working directory.</summary>
    [Fact]
    public void AFolderThatIsNoFullPathIsRefused_AndOneThatIsNotThereIsNoError()
    {
        File.WriteAllText(_copy, "{}");

        OldClaudeConfigCopy.DeleteFrom(_name);
        OldClaudeConfigCopy.DeleteFrom("");
        OldClaudeConfigCopy.DeleteFrom(Path.Combine(_user, "not-there"));

        Assert.True(File.Exists(_copy));
    }
}
