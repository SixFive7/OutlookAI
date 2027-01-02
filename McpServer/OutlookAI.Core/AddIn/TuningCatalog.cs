// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Collections.Generic;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// The Outlook settings OutlookAI keeps applied: which value is in which key, and its default. The desired numbers themselves
    /// are in the registry (<see cref="TuningReconciler.DesiredKeyPath"/>), where they can be changed.
    /// </summary>
    public static class TuningCatalog
    {
        /// <summary>The largest data file Outlook may keep, in megabytes, as Outlook stores it.</summary>
        public const string OstMaxEntryId = "ost.MaxLargeFileSize";

        /// <summary>Its default: 100 GB, so that keeping all mail offline does not stop at Outlook's own 50 GB.</summary>
        public const int OstMaxDefaultMb = 102400;

        private const int OstWarnDefaultMb = 96256;   // about 94 GB: as far below the limit as Outlook's own warning is

        /// <summary>The whole catalog: search on this PC, Cached Mode, and room in the data file.</summary>
        public static List<TuningEntry> Entries()
        {
            OfficeSettingKeys search = OfficeSettingKeys.OutlookSearch();
            var catalog = new List<TuningEntry>
            {
                new TuningEntry("search." + AddInServerContract.DisableServerAssistedSearchValueName, TuningReconciler.GroupSearch, search,
                                AddInServerContract.DisableServerAssistedSearchValueName, 1),
                new TuningEntry("search.SearchResultsCap", TuningReconciler.GroupSearch, search, "SearchResultsCap", 0),
                new TuningEntry("search.IncludeDeletedItems", TuningReconciler.GroupSearch, search, "IncludeDeletedItems", 1),
                new TuningEntry("search.DefaultSearchScope", TuningReconciler.GroupSearch, search, "DefaultSearchScope", 2),
            };
            catalog.AddRange(CachedModeSettings.CatalogEntries());

            var dataFiles = new OfficeSettingKeys(@"Outlook\PST");
            catalog.Add(new TuningEntry(OstMaxEntryId, TuningReconciler.GroupOst, dataFiles, "MaxLargeFileSize", OstMaxDefaultMb));
            catalog.Add(new TuningEntry("ost.WarnLargeFileSize", TuningReconciler.GroupOst, dataFiles, "WarnLargeFileSize", OstWarnDefaultMb));
            return catalog;
        }
    }
}
