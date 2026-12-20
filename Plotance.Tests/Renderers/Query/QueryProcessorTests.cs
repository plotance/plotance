// SPDX-FileCopyrightText: 2026 Plotance contributors <https://plotance.github.io/>
//
// SPDX-License-Identifier: MIT

using Plotance.Tests.TestHelpers;

namespace Plotance.Tests.Renderers.Query;

[Collection(nameof(QueryProcessorCollection))]
public sealed class QueryProcessorTests : IDisposable
{
    private readonly PlotanceRunner _runner = new();

    public void Dispose() => _runner.Dispose();

    [Fact]
    public void Process_WithQuery_AttachesResults()
    {
        var result = _runner.Process("""
            ```plotance
            format: table
            query: SELECT 1 AS x, 'a' AS y
            ```
            """);

        var resultSet = Assert.Single(PlotanceRunner.QueryResults(result));

        Assert.Equal(
            ["x", "y"],
            resultSet.Columns.Select(column => column.Name)
        );
        Assert.Equal([1, "a"], Assert.Single(resultSet.Rows));
    }

    [Fact]
    public void Process_WithArguments_SetsVariables()
    {
        var result = _runner.Process(
            """
            ```plotance
            format: table
            query: SELECT getvariable('year') AS year
            ```
            """,
            new Dictionary<string, string> { ["year"] = "2025" }
        );

        var resultSet = Assert.Single(PlotanceRunner.QueryResults(result));

        Assert.Equal("2025", Assert.Single(Assert.Single(resultSet.Rows)));
    }

    [Fact]
    public void Process_WithInvalidQuery_ThrowsWithLocation()
    {
        var exception = _runner.ProcessExpectingError("""
            ```plotance
            format: table
            query: SELECT * FROM no_such_table
            ```
            """);

        Assert.Equal(PlotanceRunner.FileName, exception.Path);
        Assert.Equal(3, exception.Line);
        Assert.StartsWith("Cannot execute query:", exception.Message);
        Assert.Contains("no_such_table", exception.Message);
    }

    [Fact]
    public void Render_WithTable_RendersCells()
    {
        using var document = _runner.Render("""
            ## Result

            ```plotance
            format: table
            query: SELECT 1 AS x, 'a' AS y
            ```
            """);

        var slide = Assert.Single(PlotanceRunner.Slides(document));

        Assert.Equal(
            [["x", "y"], ["1", "a"]],
            PlotanceRunner.TableCells(slide)
        );
    }

    /// <summary>
    /// Values that DuckDB.NET cannot read cause an error with the location of
    /// the query instead of a crash. The comments show the exceptions thrown
    /// by DuckDB.NET 2.0.1; other versions may throw other exceptions.
    /// </summary>
    /// <param name="expression">The SQL expression to select.</param>
    [Theory]
    // InvalidOperationException: infinite dates cannot be converted to
    // DateOnly. DuckDB.NET 1.4.1 threw ArgumentOutOfRangeException.
    [InlineData("'infinity'::DATE")]
    // ArgumentOutOfRangeException: 24:00:00 cannot be converted to TimeOnly.
    [InlineData("TIME '24:00:00'")]
    // ArgumentOutOfRangeException: the year 10000 cannot be converted to
    // DateOnly.
    [InlineData("DATE '10000-01-01'")]
    // OverflowException: the value exceeds the range of System.Decimal.
    [InlineData("99999999999999999999999999999999999999::DECIMAL(38,0)")]
    // InvalidCastException: lists of value types cannot contain NULL.
    [InlineData("[1, 2, NULL]")]
    // ArgumentException: union types are not supported.
    [InlineData("union_value(num := 2)::UNION(num INTEGER, str VARCHAR)")]
    // ArgumentException: variant types are not supported.
    [InlineData("42::VARIANT")]
    // ArgumentException: geometry types are not supported.
    [InlineData("'POINT(1 2)'::GEOMETRY")]
    public void Process_WithUnreadableValue_ThrowsWithLocation(
        string expression
    )
    {
        var exception = _runner.ProcessExpectingError($$"""
            ```plotance
            format: table
            query: SELECT {{expression}} AS v
            ```
            """);

        Assert.Equal(PlotanceRunner.FileName, exception.Path);
        Assert.Equal(3, exception.Line);
        Assert.StartsWith("Cannot execute query:", exception.Message);
    }

    [Fact]
    public void Process_WithParametersAfterFirstQuery_SetsVariables()
    {
        var result = _runner.Process("""
            ```plotance
            format: table
            query: SELECT 1 AS setup
            ```

            ```plotance
            parameters:
              - name: year
                default: "2025"
            format: table
            query: SELECT getvariable('year') AS year
            ```
            """);

        var resultSets = PlotanceRunner.QueryResults(result);

        Assert.Equal(2, resultSets.Count);
        Assert.Equal("2025", Assert.Single(Assert.Single(resultSets[1].Rows)));
    }

    /// <summary>
    /// A parameter that cannot be set as a DuckDB variable causes an error
    /// with the location instead of a crash. DuckDB receives the statement as
    /// a null-terminated string, so a parameter name containing NUL makes the
    /// SET VARIABLE statement invalid.
    /// </summary>
    [Fact]
    public void Process_WithInvalidParameterAfterFirstQuery_ThrowsWithLocation()
    {
        var exception = _runner.ProcessExpectingError("""
            ```plotance
            format: table
            query: SELECT 1 AS setup
            ```

            ```plotance
            parameters:
              - name: "a\0b"
                default: "1"
            ```
            """);

        Assert.Equal(PlotanceRunner.FileName, exception.Path);
        // The line of the value of the parameters option.
        Assert.Equal(8, exception.Line);
        Assert.StartsWith("Cannot set parameters:", exception.Message);
    }
}
