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

    /// <summary>
    /// The first block of the documents testing db_config after the
    /// connection is opened. It opens a connection to a database file so that
    /// the file can be inspected after an error.
    /// </summary>
    private const string OpenConnection = """
        ```plotance
        data_source: test.db
        format: table
        query: SELECT 1 AS setup
        ```

        """;

    /// <summary>Returns the names of the tables in the database file.</summary>
    private IReadOnlyList<string> TableNames()
    {
        using var connection = new DuckDB.NET.Data.DuckDBConnection(
            $"Data Source={_runner.PathOf("test.db")}"
        );

        connection.Open();

        using var command = connection.CreateCommand();

        command.CommandText = "SELECT table_name FROM duckdb_tables()";

        using var reader = command.ExecuteReader();
        var names = new List<string>();

        while (reader.Read())
        {
            names.Add(reader.GetString(0));
        }

        return names;
    }

    [Fact]
    public void Process_WithDbConfigAfterFirstQuery_AppliesSettings()
    {
        var result = _runner.Process(OpenConnection + $$"""
            ```plotance
            db_config:
              threads: {{Threads}}
            format: table
            query: SELECT current_setting('threads') AS v
            ```
            """);

        var resultSets = PlotanceRunner.QueryResults(result);

        Assert.Equal(2, resultSets.Count);
        Assert.Equal(
            Threads,
            Convert.ToInt64(Assert.Single(Assert.Single(resultSets[1].Rows)))
        );
    }

    [Fact]
    public void Process_WithUnknownDbConfigAfterFirstQuery_ThrowsWithLocation()
    {
        var exception = _runner.ProcessExpectingError(OpenConnection + """
            ```plotance
            db_config:
              threads: 1
              no_such_option: 1
            ```
            """);

        Assert.Equal(PlotanceRunner.FileName, exception.Path);
        Assert.Equal(9, exception.Line);
        Assert.StartsWith(
            "Cannot set db_config option no_such_option:",
            exception.Message
        );
        // The message from DuckDB.
        Assert.Contains(
            "unrecognized configuration parameter",
            exception.Message
        );
    }

    [Fact]
    public void
        Process_WithInvalidDbConfigValueAfterFirstQuery_ThrowsWithLocation()
    {
        var exception = _runner.ProcessExpectingError(OpenConnection + """
            ```plotance
            db_config:
              threads: abc
            ```
            """);

        Assert.Equal(PlotanceRunner.FileName, exception.Path);
        Assert.Equal(8, exception.Line);
        Assert.StartsWith(
            "Cannot set db_config option threads:",
            exception.Message
        );
    }

    /// <summary>
    /// Keys with special characters or SQL statements are passed to DuckDB as
    /// a single identifier. They cause an error for the key, and the SQL
    /// statements in them are not executed.
    /// </summary>
    /// <param name="yamlKey">The key in YAML double-quoted style.</param>
    /// <param name="key">The key after parsing YAML.</param>
    [Theory]
    [InlineData(@"""a\nb""", "a\nb")]
    [InlineData(@"""a\r\nb""", "a\r\nb")]
    [InlineData(@"""a\""b""", "a\"b")]
    [InlineData(@"""a'b""", "a'b")]
    [InlineData(@"""a b""", "a b")]
    [InlineData(@"""a\\b""", @"a\b")]
    [InlineData(@"""a\0b""", "a\0b")]
    [InlineData(@"""""", "")]
    [InlineData(@"""日本語""", "日本語")]
    [InlineData(
        @"""threads = 1; CREATE TABLE injected AS SELECT 1; SET threads""",
        "threads = 1; CREATE TABLE injected AS SELECT 1; SET threads"
    )]
    [InlineData(
        @"""threads\"" = '1'; CREATE TABLE injected AS SELECT 1; "
            + @"SET \""threads""",
        "threads\" = '1'; CREATE TABLE injected AS SELECT 1; SET \"threads"
    )]
    [InlineData(
        @"""threads = 1;\nCREATE TABLE injected AS SELECT 1;\n--""",
        "threads = 1;\nCREATE TABLE injected AS SELECT 1;\n--"
    )]
    public void
        Process_WithSpecialDbConfigKeyAfterFirstQuery_ThrowsWithoutInjection(
            string yamlKey,
            string key
        )
    {
        var exception = _runner.ProcessExpectingError(OpenConnection + $$"""
            ```plotance
            db_config:
              {{yamlKey}}: 1
            ```
            """);

        Assert.Equal(PlotanceRunner.FileName, exception.Path);
        Assert.Equal(8, exception.Line);
        Assert.StartsWith(
            $"Cannot set db_config option {key}:",
            exception.Message
        );
        Assert.DoesNotContain("injected", TableNames());
    }

    /// <summary>
    /// Values with quotes or SQL statements are passed to DuckDB as a single
    /// string literal.
    /// </summary>
    /// <param name="yamlValue">The value in YAML double-quoted style.</param>
    [Theory]
    [InlineData(@"""1'; CREATE TABLE injected AS SELECT 1; --""")]
    [InlineData(@"""1''; CREATE TABLE injected AS SELECT 1; --""")]
    [InlineData(@"""1\0'; CREATE TABLE injected AS SELECT 1; --""")]
    [InlineData(@"""1\n'; CREATE TABLE injected AS SELECT 1; --""")]
    public void
        Process_WithSpecialDbConfigValueAfterFirstQuery_ThrowsWithoutInjection(
            string yamlValue
        )
    {
        var exception = _runner.ProcessExpectingError(OpenConnection + $$"""
            ```plotance
            db_config:
              threads: {{yamlValue}}
            ```
            """);

        Assert.Equal(PlotanceRunner.FileName, exception.Path);
        Assert.Equal(8, exception.Line);
        Assert.StartsWith(
            "Cannot set db_config option threads:",
            exception.Message
        );
        Assert.DoesNotContain("injected", TableNames());
    }

    /// <summary>
    /// Keys and values with special characters cannot alter the connection
    /// string when the db_config is applied before opening the connection.
    /// </summary>
    [Theory]
    [InlineData(@"""threads;access_mode""", "1")]
    [InlineData(@"""threads=1;access_mode""", "READ_ONLY")]
    [InlineData("threads", @"""1;access_mode=READ_ONLY""")]
    [InlineData("threads", @"""1\"";access_mode=READ_ONLY""")]
    [InlineData("threads", @"""1';access_mode=READ_ONLY""")]
    public void
        Process_WithSpecialDbConfigBeforeFirstQuery_ThrowsWithoutInjection(
            string yamlKey,
            string yamlValue
        )
    {
        var exception = _runner.ProcessExpectingError($$"""
            ```plotance
            data_source: test.db
            db_config:
              {{yamlKey}}: {{yamlValue}}
            format: table
            query: SELECT current_setting('access_mode')
            ```
            """);

        Assert.Equal(PlotanceRunner.FileName, exception.Path);
        Assert.NotNull(exception.Line);
    }
}
