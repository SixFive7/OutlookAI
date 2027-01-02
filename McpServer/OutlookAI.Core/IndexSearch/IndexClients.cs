// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Data.OleDb;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Runtime.InteropServices;

namespace OutlookAI.Core.IndexSearch
{
    /// <summary>By which way the index is asked.</summary>
    public enum IndexProviderKind
    {
        /// <summary>System.Data.OleDb over Search.CollatorDSO: the usual way.</summary>
        OleDb = 0,

        /// <summary>ADODB, late bound: the spare way.</summary>
        AdodbCom = 1,
    }

    /// <summary>Runs Windows Search SQL against the index (SystemIndex).</summary>
    public interface IIndexClient
    {
        IndexProviderKind Provider { get; }

        /// <summary>
        /// Runs <paramref name="sql"/> and returns up to <paramref name="maxRows"/> rows, each by column name in any case. Every row is read
        /// before this returns.
        /// </summary>
        /// <param name="sql">The statement.</param>
        /// <param name="maxRows">How many rows are read at most.</param>
        /// <param name="commandTimeoutSeconds">
        /// How long the statement may take; <see cref="OleDbIndexClient.DefaultCommandTimeoutSeconds"/> when it is null. <c>outlook_health</c>
        /// gives a much shorter time, because it has to answer while Windows Search is busy.
        /// </param>
        IReadOnlyList<IReadOnlyDictionary<string, object?>> ExecuteRows(string sql, int maxRows, int? commandTimeoutSeconds = null);
    }

    /// <summary>The usual way: System.Data.OleDb over the provider of Windows Search.</summary>
    public sealed class OleDbIndexClient : IIndexClient
    {
        /// <summary>How the provider of Windows Search is opened.</summary>
        public const string ConnectionString = "Provider=Search.CollatorDSO;Extended Properties='Application=Windows';";

        /// <inheritdoc />
        public IndexProviderKind Provider => IndexProviderKind.OleDb;

        /// <summary>
        /// How long a statement may take when the caller does not say; the product always does. A test holds
        /// <c>MailService.SearchIndexTimeoutSeconds</c> to at most this. It is long because on a profile of some 50 GB an index that is
        /// busy or still being built is ordinary, and a statement that is broken off gives no answer.
        /// </summary>
        public const int DefaultCommandTimeoutSeconds = 60;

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
    /// The spare way: ADODB, late bound. Used when System.Data.OleDb fails, and always for a GROUP ON statement. That answers with a
    /// column that holds each group's own rows, and System.Data.OleDb cannot read past it: every one of 80 tries ended in a null
    /// reference inside the library (RowBinding.FreeChapter) or in 0x80040E25 (rows not released).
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
            dynamic? fields = null;
            dynamic[] columns = Array.Empty<object>();
            try
            {
                connection = CreateConnection(commandTimeoutSeconds);
                connection.Open(OleDbIndexClient.ConnectionString);

                // Through the connection, because ADO documents its CommandTimeout for Execute. The recordset that
                // gives is forward-only and read-only.
                recordset = connection.Execute(sql);

                // Each column is asked for once: it gives the value of the row the recordset stands on. Asked for again for
                // every value, a few thousand rows leave tens of thousands of objects behind that nothing lets go of.
                fields = recordset.Fields;
                int fieldCount = fields.Count;
                columns = new object[fieldCount];
                string[] names = new string[fieldCount];
                bool[] chapter = new bool[fieldCount];
                for (int i = 0; i < fieldCount; i++)
                {
                    columns[i] = fields.Item(i);
                    names[i] = (string)columns[i].Name;

                    // A GROUP ON statement's column of rows is not read: nothing here asks for the rows.
                    chapter[i] = (int)columns[i].Type == AdoChapterType;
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

                        object? value = columns[i].Value;
                        row[names[i]] = value is DBNull ? null : value;
                    }

                    rows.Add(row);
                    recordset.MoveNext();
                }
            }
            finally
            {
                foreach (object? column in columns)
                {
                    Release(column);
                }

                Release((object?)fields);
                TryCloseAndRelease(recordset);
                TryCloseAndRelease(connection);
            }

            return rows;
        }

        /// <summary>
        /// A connection, not yet open, that carries the statement's time limit: the caller's own, or the default. Without it ADO's own 30 s
        /// would stand for every caller.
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
                // It is released all the same.
            }

            Release((object)comObject);
        }

        private static void Release(object? comObject)
        {
            if (comObject != null && Marshal.IsComObject(comObject))
            {
                Marshal.ReleaseComObject(comObject);
            }
        }
    }

    /// <summary>What a statement that failed is said to have failed for.</summary>
    internal static class IndexFailures
    {
        /// <summary>
        /// The failure's own words. Windows Search gives none for most of what it breaks off, such as a statement that ran into its time limit,
        /// and then the library says only that it found none; the number says more than that.
        /// </summary>
        internal static string ReasonOf(Exception failure)
        {
            return failure is ExternalException broken && broken.Message.StartsWith("IErrorInfo.GetDescription failed", StringComparison.Ordinal)
                ? "Windows Search broke it off and gave no reason, only the number 0x" + broken.ErrorCode.ToString("X8", CultureInfo.InvariantCulture)
                : failure.Message;
        }
    }

    /// <summary>
    /// The index by the way that works on this PC: System.Data.OleDb, or ADODB where that does not. A statement that answers
    /// in groups always goes through ADODB. The choice is made here, so that a client that is put around this one gets it too.
    /// <para>
    /// The first statement that is answered decides. One that fails decides nothing: Windows Search can be stopped at that moment,
    /// and a server that remembered it would have no search until it is started again. Both ways share the statement's own limit.
    /// </para>
    /// </summary>
    public sealed class WorkingIndexClient : IIndexClient
    {
        private readonly IIndexClient _usual;
        private readonly IIndexClient _spare;
        private readonly TimeProvider _time;
        private volatile IIndexClient? _works;

        /// <summary>The client over the real index.</summary>
        public WorkingIndexClient()
            : this(new OleDbIndexClient(), new AdodbIndexClient())
        {
        }

        /// <summary>The same over two others, and on a clock of its own, for tests.</summary>
        internal WorkingIndexClient(IIndexClient usual, IIndexClient spare, TimeProvider? time = null)
        {
            _usual = usual;
            _spare = spare;
            _time = time ?? TimeProvider.System;
        }

        /// <summary>The way that works, or the usual one while nothing was answered yet.</summary>
        public IndexProviderKind Provider => (_works ?? _usual).Provider;

        /// <inheritdoc />
        public IReadOnlyList<IReadOnlyDictionary<string, object?>> ExecuteRows(string sql, int maxRows, int? commandTimeoutSeconds = null)
        {
            if (sql == null)
            {
                throw new ArgumentNullException(nameof(sql));
            }

            if (WsSqlBuilder.AnswersInGroups(sql))
            {
                return _spare.ExecuteRows(sql, maxRows, commandTimeoutSeconds);
            }

            if (_works is IIndexClient works)
            {
                return works.ExecuteRows(sql, maxRows, commandTimeoutSeconds);
            }

            long began = _time.GetTimestamp();
            IReadOnlyList<IReadOnlyDictionary<string, object?>> rows;
            try
            {
                rows = _usual.ExecuteRows(sql, maxRows, commandTimeoutSeconds);
                _works = _usual;
                return rows;
            }
            catch (Exception ex) when (ex is OleDbException || ex is InvalidOperationException || ex is NotSupportedException)
            {
                int left = (commandTimeoutSeconds ?? OleDbIndexClient.DefaultCommandTimeoutSeconds) - (int)_time.GetElapsedTime(began).TotalSeconds;
                if (left < 1 || !TrySpare(sql, maxRows, left, out rows))
                {
                    throw;
                }

                _works = _spare;
                return rows;
            }
        }

        private bool TrySpare(string sql, int maxRows, int seconds, out IReadOnlyList<IReadOnlyDictionary<string, object?>> rows)
        {
            try
            {
                rows = _spare.ExecuteRows(sql, maxRows, seconds);
                return true;
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                // The usual way's own failure is the one to tell.
                rows = Array.Empty<IReadOnlyDictionary<string, object?>>();
                return false;
            }
        }
    }

    /// <summary>Asks the index one row at once and says by which way it answered, for a test or a tool that wants to know before it begins.</summary>
    public static class IndexClientFactory
    {
        /// <summary>The product's client, asked for one row. It throws when neither way is answered.</summary>
        public static IIndexClient CreateAuto(out string report)
        {
            WorkingIndexClient client = new WorkingIndexClient();
            int rows = client.ExecuteRows("SELECT TOP 1 System.ItemUrl FROM SystemIndex", 1).Count;
            report = string.Format(CultureInfo.InvariantCulture, "IndexClient={0} (probe rows={1})", client.Provider, rows);
            return client;
        }
    }
}
