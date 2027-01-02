// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.IO;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// OutlookAI's own folder for each user, which the mail server and the add-in share: the audit log, the Outlook session
    /// registry, Outlook's start log, attachment downloads, signature backups, the add-in's temporary HTML and the server's
    /// private .NET runtime are in it.
    /// </summary>
    public static class SharedState
    {
        /// <summary>The folder: <c>%LOCALAPPDATA%\OutlookAI</c> of the user this process runs as.</summary>
        public static string Root =>
            Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "OutlookAI");
    }
}
