// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Runtime.InteropServices;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// Outlook's automation object and a store of it found by name, in one place for everything that drives Outlook
    /// through COM - the product's session, the live tests' helpers and the corpus tool, which each wrote both out
    /// (the code-sharing refactor's S5b, the survey's T14). Not part of the add-in's share of Core: the add-in runs
    /// inside Outlook and never starts one.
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
        /// The store of <paramref name="stores"/> whose display name is <paramref name="storeDisplayName"/>, compared
        /// ignoring case, or null. A store that will not open, or whose name will not read - a COM failure, or a value
        /// that is not a string - is passed over: the stores are walked with <see cref="StoreWalker"/> (question 243),
        /// so one store Outlook cannot open no longer fails the search for another. Every store it read and did not
        /// return is released; the one returned is the caller's.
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
