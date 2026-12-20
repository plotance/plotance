// SPDX-FileCopyrightText: 2026 Plotance contributors <https://plotance.github.io/>
//
// SPDX-License-Identifier: MIT

using Plotance.Tests.TestHelpers;

namespace Plotance.Tests.Renderers.Query;

[Collection(nameof(QueryProcessorCollection))]
public sealed class DbConfigTests : IDisposable
{
    private readonly PlotanceRunner _runner = new();

    public void Dispose() => _runner.Dispose();

    /// <summary>A number of threads different from the default.</summary>
    private static long Threads => Environment.ProcessorCount == 1 ? 2 : 1;

    private static object? SingleValue(
        Plotance.Renderers.Query.QueryProcessorResult result
    )
        => Assert.Single(
            Assert.Single(
                Assert.Single(PlotanceRunner.QueryResults(result)).Rows
            )
        );

    [Fact]
    public void Process_WithDbConfigBeforeFirstQuery_AppliesSettings()
    {
        var result = _runner.Process($$"""
            ```plotance
            db_config:
              threads: {{Threads}}
            format: table
            query: SELECT current_setting('threads') AS v
            ```
            """);

        Assert.Equal(Threads, Convert.ToInt64(SingleValue(result)));
    }

    [Fact]
    public void Process_WithDataSourceAndDbConfig_AppliesSettings()
    {
        var result = _runner.Process($$"""
            ```plotance
            data_source: test.db
            db_config:
              threads: {{Threads}}
            format: table
            query: SELECT current_setting('threads') AS v
            ```
            """);

        Assert.Equal(Threads, Convert.ToInt64(SingleValue(result)));
        Assert.True(File.Exists(_runner.PathOf("test.db")));
    }

    [Fact]
    public void Process_WithUnknownDbConfigBeforeFirstQuery_ThrowsWithLocation()
    {
        var exception = _runner.ProcessExpectingError("""
            ```plotance
            db_config:
              no_such_option: 1
            format: table
            query: SELECT 1
            ```
            """);

        Assert.Equal(PlotanceRunner.FileName, exception.Path);
        Assert.Equal(3, exception.Line);
        Assert.Contains("no_such_option", exception.Message);
    }

    [Fact]
    public void
        Process_WithInvalidDbConfigValueBeforeFirstQuery_ThrowsWithLocation()
    {
        var exception = _runner.ProcessExpectingError("""
            ```plotance
            db_config:
              threads: abc
            format: table
            query: SELECT 1
            ```
            """);

        Assert.Equal(PlotanceRunner.FileName, exception.Path);
        Assert.NotNull(exception.Line);
        Assert.Contains("threads", exception.Message);
    }
}
