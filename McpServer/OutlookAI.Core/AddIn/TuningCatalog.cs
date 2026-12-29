using System.Collections.Generic;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// The Outlook settings OutlookAI keeps applied, for one Office version: which value lives in which key, and its shipped
    /// default (v3 plan D22, D24, D25). The desired numbers themselves live in the registry (<see cref="TuningReconciler.DesiredKeyPath"/>),
    /// where they can be tuned.
    /// </summary>
    public static class TuningCatalog
    {
        /// <summary>The largest data file Outlook may keep, in the megabytes Outlook stores it as. OutlookAI Settings names it in a caption.</summary>
        public const string OstMaxEntryId = "ost.MaxLargeFileSize";

        /// <summary>Its shipped default: 100 GB, so that keeping all mail offline does not stop at Outlook's own 50 GB.</summary>
        public const int OstMaxDefaultMb = 102400;

        private const int OstWarnDefaultMb = 96256;   // ~94 GB, Outlook's own gap between its warning and its limit

        /// <summary>The whole catalog: local search (D22), Cached Mode (<see cref="CachedModeSettings"/>), room in the data file.</summary>
        public static List<TuningEntry> Entries(string officeVersion)
        {
            OfficeSettingKeys search = OfficeSettingKeys.OutlookSearch(officeVersion);
            var catalog = new List<TuningEntry>
            {
                new TuningEntry("search." + AddInServerContract.DisableServerAssistedSearchValueName, TuningReconciler.GroupSearch, search,
                                AddInServerContract.DisableServerAssistedSearchValueName, 1),
                new TuningEntry("search.SearchResultsCap", TuningReconciler.GroupSearch, search, "SearchResultsCap", 0),
                new TuningEntry("search.IncludeDeletedItems", TuningReconciler.GroupSearch, search, "IncludeDeletedItems", 1),
                new TuningEntry("search.DefaultSearchScope", TuningReconciler.GroupSearch, search, "DefaultSearchScope", 2),
            };
            catalog.AddRange(CachedModeSettings.CatalogEntries(officeVersion));

            var dataFiles = new OfficeSettingKeys(officeVersion, @"Outlook\PST");
            catalog.Add(new TuningEntry(OstMaxEntryId, TuningReconciler.GroupOst, dataFiles, "MaxLargeFileSize", OstMaxDefaultMb));
            catalog.Add(new TuningEntry("ost.WarnLargeFileSize", TuningReconciler.GroupOst, dataFiles, "WarnLargeFileSize", OstWarnDefaultMb));
            return catalog;
        }
    }
}
