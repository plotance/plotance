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
}
