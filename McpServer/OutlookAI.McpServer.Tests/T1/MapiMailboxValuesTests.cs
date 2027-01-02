// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Runtime.InteropServices;
using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The values of a row of the mailbox on the server, as the sweep of it reads them (<see cref="MapiMailbox.ReadValues"/>). MAPI
/// gives an error in the place of a value it could not read. A subject that did not read is not one without the tag, so the
/// sweep stops there and does not say that nothing is left.
/// </summary>
public sealed class MapiMailboxValuesTests
{
    private const uint Subject = 0x0037001F;
    private const uint SubjectError = 0x0037000A;
    private const uint Flags = 0x0E070003;
    private const int NotFound = unchecked((int)0x8004010F);
    private const int NotEnoughMemory = unchecked((int)0x8007000E);

    /// <summary>A row of two values, each a tag and a number, as MAPI lays one out: the tag, a pad, and two words.</summary>
    private static object?[] Read(uint firstTag, int first, uint secondTag, int second)
    {
        int size = 8 + 2 * IntPtr.Size;
        IntPtr buffer = Marshal.AllocHGlobal(2 * size);
        try
        {
            (uint Tag, int Number)[] values = { (firstTag, first), (secondTag, second) };
            for (int i = 0; i < values.Length; i++)
            {
                IntPtr at = buffer + i * size;
                Marshal.WriteInt32(at, unchecked((int)values[i].Tag));
                Marshal.WriteInt32(at, 4, 0);
                Marshal.WriteIntPtr(at, 8, (IntPtr)values[i].Number);
                Marshal.WriteIntPtr(at, 8 + IntPtr.Size, IntPtr.Zero);
            }

            return MapiMailbox.ReadValues(buffer, 2, new[] { Subject, Flags });
        }
        finally
        {
            Marshal.FreeHGlobal(buffer);
        }
    }

    [Fact]
    public void AValueThatDidNotRead_StopsTheReading_AndNamesOnlyTheColumnAndTheNumber()
    {
        object?[] row = Read(SubjectError, NotEnoughMemory, Flags, 4);

        InvalidOperationException thrown = Assert.Throws<InvalidOperationException>(() => MapiMailbox.RequireRead(row));
        Assert.Contains("0x0037001F", thrown.Message, StringComparison.Ordinal);
        Assert.Contains("0x8007000E", thrown.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void AValueThatIsNotThere_IsNone_AndTheRestIsRead()
    {
        object?[] row = Read(SubjectError, NotFound, Flags, 4);

        MapiMailbox.RequireRead(row);
        Assert.Equal(new object?[] { null, 4 }, row);
    }
}
