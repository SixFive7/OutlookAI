// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Runtime.InteropServices;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// Outlook's automation object, and a store found by its name, for everything that drives Outlook from outside. Not for
    /// the add-in, which runs inside Outlook.
    /// </summary>
    public static class OutlookAutomation
    {
        /// <summary>Outlook's <c>Outlook.Application</c> object, starting Outlook when it is not running.</summary>
        public static object CreateApplication()
        {
            Type progIdType = Type.GetTypeFromProgID("Outlook.Application")
                ?? throw new InvalidOperationException("Outlook.Application ProgID is not registered.");
            return Activator.CreateInstance(progIdType)
                ?? throw new InvalidOperationException("Failed to create Outlook.Application.");
        }

        /// <summary>
        /// The store with this display name, compared without regard to case, or null. A store that will not open or whose
        /// name will not read is passed over (<see cref="StoreWalker"/>), so that one broken store does not fail the search
        /// for another. The caller releases the store that is returned; the others are released here.
        /// </summary>
        public static object? FindStore(object stores, string storeDisplayName)
        {
            foreach (StoreSlot slot in StoreWalker.Walk(stores))
            {
                if (!slot.Opened)
                {
                    continue;
                }

                object candidate = slot.Store!;
                string? name = null;
                try
                {
                    name = (string?)((dynamic)candidate).DisplayName;
                }
                catch (Exception ex) when (ex is COMException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException or InvalidCastException)
                {
                }

                if (string.Equals(name, storeDisplayName, StringComparison.OrdinalIgnoreCase))
                {
                    return slot.Take();
                }
            }

            return null;
        }
    }
}
