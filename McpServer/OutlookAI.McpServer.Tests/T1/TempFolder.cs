// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// An empty folder of a test's own under the PC's temporary folder, made with it and removed with it as far as
/// <see cref="ScratchFiles"/> goes. Where a path is asked for it stands for its own.
/// </summary>
internal sealed class TempFolder : IDisposable
{
    private readonly string _path = Directory.CreateDirectory(
        Path.Combine(Path.GetTempPath(), "OutlookAI-Tests-" + Guid.NewGuid().ToString("N"))).FullName;

    public static implicit operator string(TempFolder folder) => folder._path;

    public override string ToString() => _path;

    public void Dispose() => ScratchFiles.TryDeleteTree(_path);
}
