// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Collections.Generic;
using System.Globalization;
using System.Linq;

using OutlookAI.Core.IndexSearch;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// How many rows <c>LiveOrderKeyCollationTests.WidenedSearch_NeverReturnsFewerRowsThanTheOldMailKindShape</c> asks for, so that
/// its result depends on the order-key guard and not on chance.
/// <para>
/// Mails without a received date (<c>System.Message.DateReceived</c>) can sort ahead of the dated ones and take their places in an
/// answer that is cut off; the guard keeps them from it. A search for <c>Top n</c> fetches some rows more than it needs
/// (<see cref="IndexRowFilter.ComputeSqlTop"/>). While the store has fewer undated rows than that room, the answer is the same with
/// the guard and without it, and the test would pass having shown nothing.
/// </para>
/// <para>
/// So the test counts the undated rows of the store and asks for the largest <c>Top</c> at which they are more than that room
/// (<see cref="Size"/>), worked out with the product's own formula. It then runs the statement without the guard itself and
/// reads how many dated rows came (<see cref="StatementAloneFallsShort"/>). That has to be the number that the first rows of a
/// larger sample predict (<see cref="AdmittedDatedRows"/>). A provider that puts the undated rows in another place from one
/// statement to the next so fails the test, and does not decide its result by chance.
/// </para>
/// <para>It takes counts and rows and gives sizes and counts; <c>T1/OrderKeyContestTests</c> tests every rule.</para>
/// </summary>
/// <param name="Top">The search's <c>Top</c>: the largest at which the undated rows are more than the room.</param>
/// <param name="SqlTop">The statement's <c>TOP</c> for that search - <see cref="IndexRowFilter.ComputeSqlTop"/>, scoped.</param>
/// <param name="UndatedRows">How many undated rows the store was counted to hold.</param>
public sealed record OrderKeyContest(int Top, int SqlTop, int UndatedRows)
{
    /// <summary>
    /// The fewest undated rows for which <see cref="Size"/> has an answer. That is 12 as long as a search for one row fetches 12;
    /// it is worked out here and written down nowhere.
    /// </summary>
    public static int MinimumUndatedRows
    {
        get
        {
            for (int undated = 1; undated <= WsSqlBuilder.MaxTop; undated++)
            {
                if (Size(undated) != null)
                {
                    return undated;
                }
            }

            throw new System.InvalidOperationException("No undated count up to the statement ceiling can out-number the over-fetch.");
        }
    }

    /// <summary>The room: how many rows the statement fetches beyond <see cref="Top"/>.</summary>
    public int OverFetchRoom => SqlTop - Top;

    /// <summary>
    /// The search for a store with <paramref name="undatedRows"/> rows without a received date: the largest <c>Top</c> for
    /// which <c>ComputeSqlTop(Top) - undatedRows &lt; Top</c>. When all undated rows sort ahead of the dated ones, the
    /// statement then has fewer than <c>Top</c> dated rows. Null when no <c>Top</c> of 1 or more does it (fewer than
    /// <see cref="MinimumUndatedRows"/>): that store can be searched, but it does not show whether the guard is there.
    /// </summary>
    public static OrderKeyContest? Size(int undatedRows)
    {
        if (undatedRows < 1)
        {
            return null;
        }

        for (int top = System.Math.Min(undatedRows, WsSqlBuilder.MaxTop); top >= 1; top--)
        {
            int sqlTop = IndexRowFilter.ComputeSqlTop(top, true, WsSqlBuilder.MaxTop);
            if (sqlTop - undatedRows < top)
            {
                return new OrderKeyContest(top, sqlTop, undatedRows);
            }
        }

        return null;
    }

    /// <summary>
    /// How many of <paramref name="rows"/> a search for <paramref name="kinds"/> takes and has a date for.
    /// <paramref name="take"/> counts the first rows only, in the provider's order: the first rows of a larger sample are what
    /// a smaller statement of the same kind gets.
    /// </summary>
    public static int AdmittedDatedRows(IReadOnlyList<IndexHit> rows, KindFilter kinds, int take = int.MaxValue)
        => rows.Take(take).Count(r => IndexRowFilter.Keep(r, kinds) && r.DateReceivedUtc.HasValue);

    /// <summary>
    /// Whether the statement without the guard could not have given <paramref name="top"/> dated rows: it was cut off
    /// (<paramref name="rowsReturned"/> reached <paramref name="sqlTop"/>, so there were more rows) and had fewer dated ones
    /// than the answer needs. Then the guard's second fetch changed the answer.
    /// <see cref="IndexOrderGuard.NeedsOrderKeyRefetch"/> asks for one in some other cases too.
    /// </summary>
    public static bool StatementAloneFallsShort(int rowsReturned, int sqlTop, int admittedDated, int top)
        => rowsReturned >= sqlTop && admittedDated < top;

    /// <summary>The line the test prints for one store: numbers only.</summary>
    public string Describe()
        => string.Format(
            CultureInfo.InvariantCulture,
            "contest: {0} undated row(s) against Top {1}, fetched as TOP {2} ({3} row(s) of over-fetch room) - "
                + "if the undated rows sort ahead, the statement can hold at most {4} dated row(s), fewer than {1}",
            UndatedRows,
            Top,
            SqlTop,
            OverFetchRoom,
            SqlTop - UndatedRows);
}
