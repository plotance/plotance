// SPDX-FileCopyrightText: 2026 Plotance contributors <https://plotance.github.io/>
//
// SPDX-License-Identifier: MIT

using System.Globalization;
using Plotance.Models;
using Plotance.Renderers;
using Plotance.Tests.TestHelpers;

namespace Plotance.Tests.Renderers;

/// <summary>
/// Tests for <see cref="ValueFormatter"/>. The expected values are the results
/// of casting the same values to VARCHAR in DuckDB, so these tests also detect
/// changes of the format in DuckDB.
/// </summary>
[Collection(nameof(QueryProcessorCollection))]
public sealed class ValueFormatterTests : IDisposable
{
    private readonly PlotanceRunner _runner = new();

    public void Dispose() => _runner.Dispose();

    /// <summary>
    /// Selects the expression and its VARCHAR representation, and returns the
    /// value with its column, the time zone, and the representation.
    /// </summary>
    private (
        object Value,
        QueryResultColumn Column,
        string? TimeZone,
        string Expected
    ) Select(string expression, string setup = "")
    {
        var select = $"SELECT {expression} AS v, ({expression})::VARCHAR AS s";
        var query = $"{setup} {select}".Trim();
        var result = _runner.Process($$"""
            ```plotance
            format: table
            query: |
              {{query}}
            ```
            """);
        var resultSet = PlotanceRunner.QueryResults(result)[^1];
        var row = Assert.Single(resultSet.Rows);

        return (
            row[0],
            resultSet.Columns[0],
            resultSet.TimeZone,
            (string)row[1]
        );
    }

    private void AssertSameAsDuckDb(string expression, string setup = "")
    {
        var (value, column, timeZone, expected) = Select(expression, setup);

        Assert.Equal(expected, ValueFormatter.Format(value, column, timeZone));
    }

    [Theory]
    // Strings
    [InlineData("'abc'")]
    [InlineData("'日本語'")]
    [InlineData("'line1' || chr(10) || 'line2'")]
    [InlineData("'101'::BIT")]
    [InlineData("'happy'::ENUM('happy', 'sad')")]
    // Booleans
    [InlineData("true")]
    [InlineData("false")]
    // Integers
    [InlineData("42::TINYINT")]
    [InlineData("255::UTINYINT")]
    [InlineData("-42::BIGINT")]
    [InlineData("18446744073709551615::UBIGINT")]
    [InlineData("170141183460469231731687303715884105727::HUGEINT")]
    [InlineData("-170141183460469231731687303715884105727::HUGEINT - 1")]
    [InlineData("340282366920938463463374607431768211455::UHUGEINT")]
    [InlineData("(SELECT sum(x) FROM (VALUES (1), (2)) t(x))")]
    [InlineData("12345678901234567890123::BIGNUM")]
    // Decimals
    [InlineData("1.5::DECIMAL(10,2)")]
    [InlineData("-0.05::DECIMAL(4,2)")]
    [InlineData("1.5::DECIMAL(38,4)")]
    [InlineData("0::DECIMAL(10,3)")]
    // Doubles
    [InlineData("1.5::DOUBLE")]
    [InlineData("3::DOUBLE")]
    [InlineData("0::DOUBLE")]
    [InlineData("-0.0::DOUBLE")]
    [InlineData("0.1::DOUBLE + 0.2")]
    [InlineData("-2.5::DOUBLE")]
    [InlineData("1e20::DOUBLE")]
    [InlineData("1e-7::DOUBLE")]
    [InlineData("-2.5e-7::DOUBLE")]
    [InlineData("1e15::DOUBLE")]
    [InlineData("9999999999999998::DOUBLE")]
    [InlineData("1e16::DOUBLE")]
    [InlineData("0.0001::DOUBLE")]
    [InlineData("0.00015::DOUBLE")]
    [InlineData("0.00009999::DOUBLE")]
    [InlineData("0.00001::DOUBLE")]
    [InlineData("123456789012345680000::DOUBLE")]
    [InlineData("1.7976931348623157e308::DOUBLE")]
    [InlineData("5e-324::DOUBLE")]
    [InlineData("'nan'::DOUBLE")]
    [InlineData("'inf'::DOUBLE")]
    [InlineData("'-inf'::DOUBLE")]
    // Floats
    [InlineData("0.1::FLOAT")]
    [InlineData("1.5::FLOAT")]
    [InlineData("123456789::FLOAT")]
    [InlineData("16777216::FLOAT")]
    [InlineData("3.4028235e38::FLOAT")]
    [InlineData("1e-45::FLOAT")]
    [InlineData("'-inf'::FLOAT")]
    // Dates and times
    [InlineData("DATE '2026-03-01'")]
    [InlineData("DATE '0044-03-15'")]
    [InlineData("TIMESTAMP '2026-03-01 13:05:09'")]
    [InlineData("TIMESTAMP '2026-03-01 00:00:00'")]
    [InlineData("TIMESTAMP '2026-03-01 13:05:09.123'")]
    [InlineData("TIMESTAMP '2026-03-01 13:05:09.120'")]
    [InlineData("TIMESTAMP '2026-03-01 13:05:09.123456'")]
    [InlineData("TIMESTAMP '0044-03-15 01:02:03'")]
    [InlineData("TIMESTAMP_S '2026-03-01 13:05:09'")]
    [InlineData("TIMESTAMP_MS '2026-03-01 13:05:09.123'")]
    [InlineData("date_trunc('month', DATE '2026-03-27')")]
    [InlineData("TIME '13:05:09'")]
    [InlineData("TIME '00:00:00'")]
    [InlineData("TIME '13:05:09.5'")]
    [InlineData("TIME '13:05:09.000001'")]
    [InlineData("TIMETZ '13:05:09+09'")]
    [InlineData("TIMETZ '13:05:09+00'")]
    [InlineData("TIMETZ '13:05:09.25-03:30'")]
    // Intervals
    [InlineData("INTERVAL 1 DAY")]
    [InlineData("INTERVAL 2 DAY")]
    [InlineData("INTERVAL '1 month'")]
    [InlineData("INTERVAL '12 months'")]
    [InlineData("INTERVAL '1 year 2 months 3 days 04:05:06.7'")]
    [InlineData("INTERVAL '2 years 1 day 00:00:00.5'")]
    [InlineData("-INTERVAL '1 year 2 months 3 days 04:05:06'")]
    [InlineData("INTERVAL '-1 month 3 days'")]
    [InlineData("INTERVAL '1 month -3 days -01:00:00'")]
    [InlineData("INTERVAL 90 MINUTE")]
    [InlineData("-INTERVAL 90 MINUTE")]
    [InlineData("INTERVAL 36 HOUR")]
    [InlineData("INTERVAL 100 HOUR")]
    [InlineData("INTERVAL 1 MICROSECOND")]
    [InlineData("INTERVAL 0 SECOND")]
    // Other scalar types
    [InlineData("'7a8b1f1c-0000-4000-8000-00000000000A'::UUID")]
    [InlineData("'abc'::BLOB")]
    [InlineData("''::BLOB")]
    [InlineData("'\\x00\\xFFa'::BLOB")]
    [InlineData("'a b\\x5C'::BLOB")]
    [InlineData("'\\x7F\\x20~\\x0A\\x22\\x27'::BLOB")]
    // Lists
    [InlineData("[1, 2]")]
    [InlineData("[1, 2]::INTEGER[2]")]
    [InlineData("[]::INTEGER[]")]
    [InlineData("[[1, 2], [3]]")]
    [InlineData("['a', NULL]")]
    [InlineData(
        "['a b', 'NULL', 'null', '', 'x,y', ' lead', "
            + "'trail ', 'b''c', 'b\"c', 'a\\b']"
    )]
    [InlineData(
        "['a:b', 'a=b', 'a[b', 'a]b', 'a{b', "
            + "'a}b', 'a(b', 'a)b', 'a;b', 'a#b']"
    )]
    [InlineData(
        "[chr(10), chr(9) || 'a', 'a' || chr(9) || 'b', "
            + "'a' || chr(10) || 'b', 'é', '-', '1']"
    )]
    [InlineData("[true, false]")]
    [InlineData("[1.50::DECIMAL(4,2)]")]
    [InlineData("[1.0::DOUBLE, 2.5, 1e20]")]
    [InlineData("[DATE '2026-03-01']")]
    [InlineData("[TIMESTAMP '2026-03-01 13:05:09']")]
    [InlineData("[TIME '01:02:03.5']")]
    [InlineData("['abc'::BLOB, '\\x00'::BLOB]")]
    [InlineData("[INTERVAL 1 DAY]")]
    [InlineData("['7a8b1f1c-0000-4000-8000-000000000001'::UUID]")]
    [InlineData("[1::HUGEINT]")]
    // Structs
    [InlineData("{'a': 1, 'b': 'x'}")]
    [InlineData("{'k''q': 1, 'a b': NULL}")]
    [InlineData("{'k k': 'v v', 'x': ''}")]
    [InlineData("{'s': {'t': 1}}")]
    [InlineData("{'k': [1, 2]}")]
    [InlineData("[{'x': 'y z'}]")]
    // Maps
    [InlineData("MAP {'k': 1}")]
    [InlineData("MAP {1: 'a'}")]
    [InlineData("MAP {'a b': [1]}")]
    [InlineData("MAP {'x,y': 'NULL'}")]
    [InlineData("MAP {'k': {'a': 1}}")]
    [InlineData("[MAP {'k': 1}]")]
    public void Format_WithValue_ReturnsSameAsDuckDb(string expression)
        => AssertSameAsDuckDb(expression);

    /// <summary>
    /// TIMESTAMP WITH TIME ZONE values are shown in the time zone of the
    /// DuckDB session after the query.
    /// </summary>
    [Theory]
    [InlineData("")]
    [InlineData("SET TimeZone = 'UTC';")]
    [InlineData("SET TimeZone = 'Asia/Tokyo';")]
    [InlineData("SET TimeZone = 'Asia/Kolkata';")]
    [InlineData("SET TimeZone = 'America/St_Johns';")]
    [InlineData("SET TimeZone = 'America/New_York';")]
    public void Format_WithTimestampTz_ReturnsSameAsDuckDb(string setup)
    {
        AssertSameAsDuckDb("TIMESTAMPTZ '2026-03-01 13:05:09+00'", setup);
        AssertSameAsDuckDb("TIMESTAMPTZ '2026-07-01 13:05:09.25+00'", setup);
    }

    [Fact]
    public void Format_WithNull_ReturnsEmpty()
    {
        var (value, column, timeZone, _) = Select("'x'");

        Assert.Equal("", ValueFormatter.Format(DBNull.Value, column, timeZone));
        Assert.Equal("", ValueFormatter.Format(null));
        _ = value;
    }

    /// <summary>The result does not depend on the current culture.</summary>
    [Theory]
    [InlineData("de-DE")]
    [InlineData("ja-JP")]
    [InlineData("en-US")]
    [InlineData("ar-SA")]
    public void Format_WithCulture_ReturnsSameAsDuckDb(string culture)
    {
        var originalCulture = CultureInfo.CurrentCulture;

        try
        {
            CultureInfo.CurrentCulture = new CultureInfo(culture);

            foreach (
                var expression in new[] {
                    "1.5::DOUBLE",
                    "1e20::DOUBLE",
                    "0.1::FLOAT",
                    "1234567.5::DECIMAL(10,2)",
                    "-42::BIGINT",
                    "DATE '2026-03-01'",
                    "TIMESTAMP '2026-03-01 13:05:09.5'",
                    "TIME '13:05:09'",
                    "TIMETZ '13:05:09-03:30'",
                    "INTERVAL '1 year 2 months 3 days 04:05:06.7'",
                    "[1.5::DOUBLE, 2.5]",
                    "true"
                }
            )
            {
                AssertSameAsDuckDb(expression);
            }

            AssertSameAsDuckDb(
                "TIMESTAMPTZ '2026-03-01 13:05:09+00'",
                "SET TimeZone = 'America/St_Johns';"
            );
        }
        finally
        {
            CultureInfo.CurrentCulture = originalCulture;
        }
    }

    [Fact]
    public void Render_WithTable_FormatsCellsSameAsDuckDb()
    {
        using var document = _runner.Render("""
            ## Table

            ```plotance
            format: table
            query: |
              SELECT
                DATE '2026-03-01' AS d,
                TIMESTAMP '2026-03-01 13:05:09' AS ts,
                1.50::DECIMAL(4,2) AS dec,
                3::DOUBLE AS dbl,
                true AS b,
                [1, 2] AS l,
                NULL AS n,
                'line1' || chr(10) || 'line2' AS s
            ```
            """);

        var slide = Assert.Single(PlotanceRunner.Slides(document));

        Assert.Equal(
            [
                ["d", "ts", "dec", "dbl", "b", "l", "n", "s"],
                [
                    "2026-03-01",
                    "2026-03-01 13:05:09",
                    "1.50",
                    "3.0",
                    "true",
                    "[1, 2]",
                    "",
                    "line1\nline2"
                ]
            ],
            PlotanceRunner.TableCells(slide)
        );
    }
}
