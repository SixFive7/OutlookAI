// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Runtime.InteropServices;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// Sets the notes of a contact or a contact group with their formatting. Outlook gives them to a late-bound call, and refuses
    /// to take them from one, even those it gave itself. So they are set through its own interfaces. Of each only this one
    /// property is declared, at its place in Outlook's type library.
    /// </summary>
    internal static class FormattedNotes
    {
        /// <summary>Sets them as RTF and saves nothing. On Outlook's own thread.</summary>
        internal static void Set(object item, byte[] rtf)
        {
            if (item is IGroupNotes group)
            {
                group.RTFBody = rtf;
            }
            else
            {
                ((IContactNotes)item).RTFBody = rtf;
            }
        }
    }

    /// <summary><c>_ContactItem</c>.</summary>
    [ComImport]
    [Guid("00063021-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsDual)]
    internal interface IContactNotes
    {
        /// <summary>Stands for the 317 members before it: .NET leaves that many places open for this name.</summary>
        void _VtblGap1_317();

        /// <summary>The notes as RTF.</summary>
        object? RTFBody
        {
            [return: MarshalAs(UnmanagedType.Struct)]
            get;
            [param: MarshalAs(UnmanagedType.Struct)]
            set;
        }
    }

    /// <summary><c>_DistListItem</c>.</summary>
    [ComImport]
    [Guid("00063081-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsDual)]
    internal interface IGroupNotes
    {
        /// <summary>Stands for the 97 members before it.</summary>
        void _VtblGap1_97();

        /// <summary>The notes as RTF.</summary>
        object? RTFBody
        {
            [return: MarshalAs(UnmanagedType.Struct)]
            get;
            [param: MarshalAs(UnmanagedType.Struct)]
            set;
        }
    }
}
