// SPDX-FileCopyrightText: 2025 Plotance contributors <https://plotance.github.io/>
//
// SPDX-License-Identifier: MIT

using System.Data.Common;
using DuckDB.NET.Native;

namespace Plotance.Models;

/// <summary>
/// Represents a set of results from a database query, including column metadata
/// and row data.
/// </summary>
/// <param name="Columns">
/// The list of columns in the result set, containing name and type information.
/// </param>
/// <param name="Rows">
/// The list of rows in the result set. Each row is a list of values
/// corresponding to the columns.
/// </param>
/// <param name="TimeZone">
/// The time zone of the DuckDB session after the query is executed, used to
/// display values of type TIMESTAMP WITH TIME ZONE. Null if the result set has
/// no such columns or the time zone is unknown.
/// </param>
public sealed record QueryResultSet(
    IReadOnlyList<QueryResultColumn> Columns,
    IReadOnlyList<IReadOnlyList<object>> Rows,
    string? TimeZone = null
)
{
    /// <summary>
    /// The name of the DuckDB type of INTERVAL columns returned by
    /// <see cref="DbDataReader.GetDataTypeName"/>.
    /// </summary>
    private const string IntervalTypeName = "Interval";

    /// <summary>Creates a QueryResultSet from a data reader.</summary>
    /// <remarks>
    /// INTERVAL values are read as <see cref="DuckDBInterval"/> instead of
    /// <see cref="TimeSpan"/>, because TimeSpan cannot represent months and
    /// does not distinguish days from 24 hours.
    /// </remarks>
    /// <param name="reader">
    /// The data reader to extract results from. The reader must be positioned
    /// before the first record.
    /// </param>
    /// <returns>
    /// A QueryResultSet containing the columns and rows from the data reader.
    /// </returns>
    public static QueryResultSet FromDataReader(DbDataReader reader)
    {
        var columns = new List<QueryResultColumn>();

        for (var i = 0; i < reader.FieldCount; i++)
        {
            var typeName = reader.GetDataTypeName(i);

            columns.Add(
                new QueryResultColumn(
                    Name: reader.GetName(i),
                    Type: typeName == IntervalTypeName
                        ? typeof(DuckDBInterval)
                        : reader.GetFieldType(i),
                    TypeName: typeName
                )
            );
        }

        var rows = new List<IReadOnlyList<object>>();

        while (reader.Read())
        {
            var row = new List<object>();

            for (var i = 0; i < reader.FieldCount; i++)
            {
                if (
                    columns[i].TypeName == IntervalTypeName
                        && !reader.IsDBNull(i)
                )
                {
                    row.Add(reader.GetFieldValue<DuckDBInterval>(i));
                }
                else
                {
                    row.Add(reader.GetValue(i));
                }
            }

            rows.Add(row);
        }

        return new QueryResultSet(Columns: columns, Rows: rows);
    }
}

/// <summary>Represents metadata for a column in a query result set.</summary>
/// <param name="Name">The name of the column.</param>
/// <param name="Type">The .NET type of the values in the column.</param>
/// <param name="TypeName">
/// The name of the DuckDB type of the column returned by
/// <see cref="DbDataReader.GetDataTypeName"/>, such as <c>TimestampTz</c>,
/// <c>Struct</c>, or <c>Map</c>, if known.
/// </param>
public sealed record QueryResultColumn(
    string Name,
    Type Type,
    string? TypeName = null
);
