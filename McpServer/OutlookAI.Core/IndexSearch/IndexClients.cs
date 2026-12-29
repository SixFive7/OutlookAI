using System;
using System.Collections.Generic;
using System.Data.OleDb;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Runtime.InteropServices;

namespace OutlookAI.Core.IndexSearch
{
    /// <summary>Which query path reached the SystemIndex (v3.MD section 0.6 Phase 1: record either way).</summary>
    public enum IndexProviderKind
    {
        /// <summary>System.Data.OleDb over Search.CollatorDSO - the primary path.</summary>
        OleDb = 0,

        /// <summary>Late-bound ADODB COM (probe-proven on this machine) - the fallback path.</summary>
        AdodbCom = 1,
    }

    /// <summary>Executes Windows Search SQL against the SystemIndex catalog.</summary>
    public interface IIndexClient
    {
        /// <summary>Which provider this client uses.</summary>
        IndexProviderKind Provider { get; }

        /// <summary>
        /// Runs <paramref name="sql"/> and returns up to <paramref name="maxRows"/> rows as
        /// case-insensitive column-name -> value maps. WS-SQL recordsets are forward-only;
        /// rows are drained eagerly.
        /// </summary>
        /// <param name="commandTimeoutSeconds">
        /// Per-query timeout. Defaults to <see cref="OleDbIndexClient.DefaultCommandTimeoutSeconds"/>.
        /// outlook_health passes a much shorter one: it must answer while the machine is
        /// struggling, and a saturated indexer is exactly when it gets asked.
        /// </param>
        IReadOnlyList<IReadOnlyDictionary<string, object?>> ExecuteRows(string sql, int maxRows, int? commandTimeoutSeconds = null);
    }

    /// <summary>Primary client: System.Data.OleDb over the Search.CollatorDSO provider.</summary>
    public sealed class OleDbIndexClient : IIndexClient
    {
        /// <summary>Connection string from the validated probes (v3.MD section 4).</summary>
        public const string ConnectionString = "Provider=Search.CollatorDSO;Extended Properties='Application=Windows';";

        /// <inheritdoc />
        public IndexProviderKind Provider => IndexProviderKind.OleDb;

        /// <summary>
        /// Default per-query timeout for index queries - the fallback for a caller that
        /// passes none. Every product call site passes one; only tests still rely on this.
        /// <para>
        /// It is a CEILING as well as a default: T1 asserts the search path never asks for
        /// more index time than this, so it must stay at or above
        /// <c>MailService.SearchIndexTimeoutSeconds</c>. Raised from 30 to 60 on 2026-08-19
        /// when that one moved, for the same reason - on a ~50 GB profile a saturated or
        /// still-building index is an ordinary state, and a statement that gives up hands
        /// back a degraded answer where one that waits hands back the real one.
        /// </para>
        /// </summary>
        public const int DefaultCommandTimeoutSeconds = 60;

        // Q125 triage of CA2100, 2026-10-04: a false positive, suppressed here and only here.
        [SuppressMessage("Security", "CA2100:Review SQL queries for security vulnerabilities",
            Justification = "Every statement this runs is built by WsSqlBuilder, which takes a search only as SearchWords cuts it - words of letters, digits and underscores, and the word as typed without double quotes, stars and control characters, inside phrase quotes - and doubles every single quote in every string literal it emits (WsSqlBuilderTests pins both). Search.CollatorDSO takes no command parameters, so escaping is the only way a value can travel, and WS-SQL is SELECT-only over the user's own security-trimmed SystemIndex.")]
        public IReadOnlyList<IReadOnlyDictionary<string, object?>> ExecuteRows(string sql, int maxRows, int? commandTimeoutSeconds = null)
        {
            if (sql == null)
            {
                throw new ArgumentNullException(nameof(sql));
            }

            List<IReadOnlyDictionary<string, object?>> rows = new List<IReadOnlyDictionary<string, object?>>();
            using (OleDbConnection connection = new OleDbConnection(ConnectionString))
            {
                connection.Open();
                using (OleDbCommand command = new OleDbCommand(sql, connection))
                {
                    command.CommandTimeout = commandTimeoutSeconds ?? DefaultCommandTimeoutSeconds;
                    using (OleDbDataReader reader = command.ExecuteReader())
                    {
                        int fieldCount = reader.FieldCount;
                        string[] names = new string[fieldCount];
                        for (int i = 0; i < fieldCount; i++)
                        {
                            names[i] = reader.GetName(i);
                        }

                        while (rows.Count < maxRows && reader.Read())
                        {
                            Dictionary<string, object?> row = new Dictionary<string, object?>(fieldCount, StringComparer.OrdinalIgnoreCase);
                            for (int i = 0; i < fieldCount; i++)
                            {
                                object value = reader.GetValue(i);
                                row[names[i]] = value is DBNull ? null : value;
                            }

                            rows.Add(row);
                        }
                    }
                }
            }

            return rows;
        }
    }

    /// <summary>
    /// Fallback client: late-bound ADODB COM (the exact path the section-5 probe scripts
    /// proved on this machine). Used when the OleDb provider path fails, and always for a GROUP ON
    /// statement: that answers with a column holding each group's own rows, and System.Data.OleDb
    /// cannot read past it - 80 of 80 tries on the indexed guest on 2026-12-28 ended in a null
    /// reference inside the library (RowBinding.FreeChapter) or in 0x80040E25 (rows not released).
    /// ADODB gave the right counts 10 times out of 10, in about a tenth of a second.
    /// </summary>
    public sealed class AdodbIndexClient : IIndexClient
    {
        /// <summary>ADO's <c>adChapter</c>: a column that holds rows of its own (DataTypeEnum).</summary>
        private const int AdoChapterType = 136;

        /// <inheritdoc />
        public IndexProviderKind Provider => IndexProviderKind.AdodbCom;

        /// <inheritdoc />
        public IReadOnlyList<IReadOnlyDictionary<string, object?>> ExecuteRows(string sql, int maxRows, int? commandTimeoutSeconds = null)
        {
            if (sql == null)
            {
                throw new ArgumentNullException(nameof(sql));
            }

            List<IReadOnlyDictionary<string, object?>> rows = new List<IReadOnlyDictionary<string, object?>>();
            dynamic? connection = null;
            dynamic? recordset = null;
            try
            {
                connection = CreateConnection(commandTimeoutSeconds);
                connection.Open(OleDbIndexClient.ConnectionString);

                // Through the connection, not a recordset of our own: ADO documents the connection's
                // CommandTimeout for Execute. The recordset it returns is forward-only and read-only.
                recordset = connection.Execute(sql);

                dynamic fields = recordset.Fields;
                int fieldCount = fields.Count;
                string[] names = new string[fieldCount];
                bool[] chapter = new bool[fieldCount];
                for (int i = 0; i < fieldCount; i++)
                {
                    dynamic field = fields.Item(i);
                    names[i] = (string)field.Name;

                    // A GROUP ON statement's column of rows is not read: nothing here asks for the rows.
                    chapter[i] = (int)field.Type == AdoChapterType;
                }

                while (rows.Count < maxRows && !(bool)recordset.EOF)
                {
                    Dictionary<string, object?> row = new Dictionary<string, object?>(fieldCount, StringComparer.OrdinalIgnoreCase);
                    for (int i = 0; i < fieldCount; i++)
                    {
                        if (chapter[i])
                        {
                            continue;
                        }

                        object? value = fields.Item(i).Value;
                        row[names[i]] = value is DBNull ? null : value;
                    }

                    rows.Add(row);
                    recordset.MoveNext();
                }
            }
            finally
            {
                TryCloseAndRelease(recordset);
                TryCloseAndRelease(connection);
            }

            return rows;
        }

        /// <summary>
        /// An unopened connection that carries the statement's time limit, under the same rule as the primary
        /// client: the caller's own, or the default. Until 2026-12-28 the argument was ignored here and ADO's
        /// own 30 s stood for every caller, outlook_health's 4 s included.
        /// </summary>
        internal static object CreateConnection(int? commandTimeoutSeconds)
        {
            Type connectionType = Type.GetTypeFromProgID("ADODB.Connection")
                ?? throw new InvalidOperationException("ADODB.Connection ProgID is not registered.");
            dynamic connection = Activator.CreateInstance(connectionType)
                ?? throw new InvalidOperationException("Failed to create ADODB.Connection.");
            connection.CommandTimeout = commandTimeoutSeconds ?? OleDbIndexClient.DefaultCommandTimeoutSeconds;
            return connection;
        }

        private static void TryCloseAndRelease(dynamic? comObject)
        {
            if (comObject == null)
            {
                return;
            }

            try
            {
                if ((int)comObject.State != 0)
                {
                    comObject.Close();
                }
            }
            catch (COMException)
            {
                // Best-effort close; release below regardless.
            }

            object o = comObject;
            if (Marshal.IsComObject(o))
            {
                Marshal.ReleaseComObject(o);
            }
        }
    }

    /// <summary>What a statement that failed is said to have failed for.</summary>
    internal static class IndexFailures
    {
        /// <summary>
        /// The failure's own words. Windows Search gives none for most of what it breaks off, a statement that ran into its time limit among them, and
        /// then the library tells only that it found none: the number says more than that.
        /// </summary>
        internal static string ReasonOf(Exception failure)
        {
            return failure is ExternalException broken && broken.Message.StartsWith("IErrorInfo.GetDescription failed", StringComparison.Ordinal)
                ? "Windows Search broke it off and gave no reason, only the number 0x" + broken.ErrorCode.ToString("X8", CultureInfo.InvariantCulture)
                : failure.Message;
        }
    }

    /// <summary>Chooses the working index client (OleDb primary, ADODB COM fallback).</summary>
    public static class IndexClientFactory
    {
        /// <summary>
        /// Probes the OleDb x CollatorDSO path with a TOP 1 statement; on failure falls
        /// back to ADODB COM. <paramref name="report"/> describes the outcome for the
        /// decision log (record either way - v3.MD section 0.6 Phase 1).
        /// </summary>
        public static IIndexClient CreateAuto(out string report)
        {
            const string probeSql = "SELECT TOP 1 System.ItemUrl FROM SystemIndex";
            OleDbIndexClient oleDb = new OleDbIndexClient();
            try
            {
                int probeRows = oleDb.ExecuteRows(probeSql, 1).Count;
                report = string.Format(
                    CultureInfo.InvariantCulture,
                    "IndexClient=OleDb (Search.CollatorDSO via System.Data.OleDb; probe rows={0})",
                    probeRows);
                return oleDb;
            }
            catch (Exception oleDbError) when (oleDbError is OleDbException || oleDbError is InvalidOperationException || oleDbError is NotSupportedException || oleDbError is PlatformNotSupportedException)
            {
                AdodbIndexClient adodb = new AdodbIndexClient();

                // 30 s, not the default 60: the first way in may have used up its own 60 already.
                int probeRows = adodb.ExecuteRows(probeSql, 1, 30).Count;
                report = string.Format(
                    CultureInfo.InvariantCulture,
                    "IndexClient=AdodbCom fallback (OleDb failed: {0}: {1}; ADODB probe rows={2})",
                    oleDbError.GetType().Name,
                    oleDbError.Message,
                    probeRows);
                return adodb;
            }
        }
    }
}
