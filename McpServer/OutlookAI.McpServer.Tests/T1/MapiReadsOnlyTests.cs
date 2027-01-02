// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;
using System.Runtime.InteropServices;
using OutlookAI.Core.Mapi;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Nothing the product does through MAPI can write, however a mailbox was opened. A shared mailbox has to be opened
/// with all the access the account has in it (<see cref="MapiQuestions.HowToOpen"/>), and that can be the right to
/// change every mail there. So what may be called at all is held here: a method that writes is declared without its
/// parameters, and no other way leads into an opened mailbox.
/// </summary>
public sealed class MapiReadsOnlyTests
{
    /// <summary>What the product may ask of MAPI's objects. Each of them reads, opens or lets go.</summary>
    private static readonly string[] MayBeCalled =
    {
        "IMapiFolder.GetHierarchyTable", "IMapiFolder.GetProps", "IMapiSession.Logoff", "IMapiSession.OpenMsgStore", "IMapiStore.GetProps",
        "IMapiStore.GetReceiveFolder", "IMapiStore.OpenEntry", "IMapiTable.QueryRows", "IMapiTable.SetColumns",
    };

    private static readonly Type[] Product = typeof(MapiQuestions).Assembly.GetTypes().Concat(typeof(OutlookAI.Core.AddIn.ComObjects).Assembly.GetTypes()).ToArray();

    [Fact]
    public void NoMethodThatWrites_IsDeclaredSoThatItCanBeCalled()
    {
        Type[] mapi = Product.Where(IsMapi).ToArray();

        Assert.Equal(new[] { "IMapiFolder", "IMapiSession", "IMapiStore", "IMapiTable" }, mapi.Select(t => t.Name).Order(StringComparer.Ordinal));
        Assert.Equal(
            MayBeCalled,
            mapi.SelectMany(t => t.GetMethods()).Where(m => m.GetParameters().Length > 0 || m.ReturnType != typeof(void)).Select(NameOf).Order(StringComparer.Ordinal));
        Assert.Equal(
            new[] { "MAPIFreeBuffer", "MAPIInitialize", "MAPILogonEx" },
            IlReader.StringsOf(typeof(OutlookMapiLibrary)).Where(s => s.StartsWith("MAPI", StringComparison.Ordinal)).Order(StringComparer.Ordinal));
    }

    /// <summary>
    /// None of the others is called either, and a mailbox and what it holds are each opened in one place.
    /// </summary>
    [Fact]
    public void TheProductCallsNothingElse_AndOpensInOnePlaceEach()
    {
        List<(string Called, string By)> calls = Product
            .SelectMany(t => IlReader.BodiesOf(t).SelectMany(body => IlReader.Read(body)
                .Where(i => i.Method?.DeclaringType is Type of && IsMapi(of))
                .Select(i => (NameOf(i.Method!), Outermost(t).Name))))
            .ToList();

        Assert.Equal(MayBeCalled, calls.Select(c => c.Called).Distinct().Order(StringComparer.Ordinal));
        Assert.Equal(new[] { nameof(MapiRows) }, calls.Where(c => c.Called == "IMapiStore.OpenEntry").Select(c => c.By));
        Assert.Equal(new[] { nameof(MapiQuestions) }, calls.Where(c => c.Called == "IMapiSession.OpenMsgStore").Select(c => c.By));
    }

    /// <summary>
    /// MAPI_MODIFY (0x1) and MAPI_BEST_ACCESS (0x10) are flags of the call that opens a folder. Without them it is for
    /// reading.
    /// </summary>
    [Fact]
    public void AFolder_IsOpenedForReading_FromWhereverItIsRead()
    {
        StoreThatIsAsked store = new();

        Assert.All(Enum.GetValues<ReadFrom>(), from => Assert.Same(store.Folder, MapiRows.OpenToRead(store, new byte[] { 1, 2 }, from)));
        Assert.Same(store.Folder, MapiRows.OpenToRead(store, new byte[] { 3 }));

        Assert.Equal(new[] { ("0102", 0u), ("0102", 0x200u), ("0102", 0x4000u), ("03", 0u) }, store.Opened);
    }

    /// <summary>
    /// That a copy does not hold a folder is an answer when the copy alone is asked, and no other failure is one.
    /// </summary>
    [Fact]
    public void AFolderThatIsNotInTheCopy_IsNone_AndAnyOtherFailureIsSaid()
    {
        const int NotFound = unchecked((int)0x8004010F);
        const int Denied = unchecked((int)0x80070005);
        static IMapiFolder? Open(int answer, ReadFrom from) => MapiRows.OpenToRead(new StoreThatIsAsked { Answer = answer }, new byte[] { 1 }, from);

        Assert.Null(Open(NotFound, ReadFrom.TheCopyHere));
        Assert.Equal(Denied, Assert.Throws<MapiCallException>(() => Open(Denied, ReadFrom.TheCopyHere)).HResult);
        Assert.Equal(NotFound, Assert.Throws<MapiCallException>(() => Open(NotFound, ReadFrom.WhereTheMailboxIs)).HResult);
        Assert.Equal(NotFound, Assert.Throws<MapiCallException>(() => Open(NotFound, ReadFrom.TheServer)).HResult);
    }

    private static bool IsMapi(Type type) =>
        type.IsImport && type.GetCustomAttribute<GuidAttribute>()?.Value is string guid
        && guid.StartsWith("000203", StringComparison.Ordinal) && guid.EndsWith("-0000-0000-c000-000000000046", StringComparison.OrdinalIgnoreCase);

    private static Type Outermost(Type type) => type.DeclaringType == null ? type : Outermost(type.DeclaringType);

    private static string NameOf(MethodBase method) => method.DeclaringType!.Name + "." + method.Name;

    private sealed class StoreThatIsAsked : IMapiStore
    {
        internal List<(string Id, uint Flags)> Opened { get; } = new();

        internal FolderThatIsOpened Folder { get; } = new();

        internal int Answer { get; init; }

        public int OpenEntry(uint idLength, byte[]? id, IntPtr interfaceId, uint flags, out uint type, out object? opened)
        {
            Assert.Equal((uint)id!.Length, idLength);
            Opened.Add((Convert.ToHexString(id), flags));
            type = 3; // MAPI_FOLDER
            opened = Answer < 0 ? null : Folder;
            return Answer;
        }

        public int GetProps(uint[] tags, uint flags, out uint count, out IntPtr values) => throw new NotSupportedException();

        public int GetReceiveFolder(string messageClass, uint flags, out uint idLength, out IntPtr id, IntPtr explicitClass) => throw new NotSupportedException();

        public void GetLastError() => throw new NotSupportedException();

        public void SaveChanges() => throw new NotSupportedException();

        public void GetPropList() => throw new NotSupportedException();

        public void OpenProperty() => throw new NotSupportedException();

        public void SetProps() => throw new NotSupportedException();

        public void DeleteProps() => throw new NotSupportedException();

        public void CopyTo() => throw new NotSupportedException();

        public void CopyProps() => throw new NotSupportedException();

        public void GetNamesFromIDs() => throw new NotSupportedException();

        public void GetIDsFromNames() => throw new NotSupportedException();

        public void Advise() => throw new NotSupportedException();

        public void Unadvise() => throw new NotSupportedException();

        public void CompareEntryIDs() => throw new NotSupportedException();

        public void SetReceiveFolder() => throw new NotSupportedException();
    }

    private sealed class FolderThatIsOpened : IMapiFolder
    {
        public int GetProps(uint[] tags, uint flags, out uint count, out IntPtr values) => throw new NotSupportedException();

        public int GetHierarchyTable(uint flags, out IMapiTable? table) => throw new NotSupportedException();

        public void GetLastError() => throw new NotSupportedException();

        public void SaveChanges() => throw new NotSupportedException();

        public void GetPropList() => throw new NotSupportedException();

        public void OpenProperty() => throw new NotSupportedException();

        public void SetProps() => throw new NotSupportedException();

        public void DeleteProps() => throw new NotSupportedException();

        public void CopyTo() => throw new NotSupportedException();

        public void CopyProps() => throw new NotSupportedException();

        public void GetNamesFromIDs() => throw new NotSupportedException();

        public void GetIDsFromNames() => throw new NotSupportedException();

        public void GetContentsTable() => throw new NotSupportedException();
    }
}
