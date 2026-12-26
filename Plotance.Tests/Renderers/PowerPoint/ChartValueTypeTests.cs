// SPDX-FileCopyrightText: 2026 Plotance contributors <https://plotance.github.io/>
//
// SPDX-License-Identifier: MIT

using Plotance.Tests.TestHelpers;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace Plotance.Tests.Renderers.PowerPoint;

/// <summary>Tests for the types of values in charts.</summary>
[Collection(nameof(QueryProcessorCollection))]
public sealed class ChartValueTypeTests : IDisposable
{
    private readonly PlotanceRunner _runner = new();

    public void Dispose() => _runner.Dispose();

    /// <summary>
    /// Integer types, including HUGEINT and UHUGEINT (the type of
    /// <c>sum()</c> of integers), are rendered as numbers.
    /// </summary>
    /// <param name="format">The chart format.</param>
    /// <param name="expression">The SQL expression of the values.</param>
    /// <param name="zeroMinimum">
    /// Whether the minimum of the value axis is fixed to zero, that is, all
    /// values are non-negative.
    /// </param>
    [Theory]
    [InlineData("bar", "sum(x)", true)]
    [InlineData("bar", "-sum(x)", false)]
    [InlineData("bar", "sum(x)::UHUGEINT", true)]
    [InlineData("bar", "sum(x)::BIGINT", true)]
    [InlineData("area", "sum(x)", true)]
    [InlineData("area", "-sum(x)", false)]
    public void Render_WithIntegerValues_RendersNumbers(
        string format,
        string expression,
        bool zeroMinimum
    )
    {
        using var document = _runner.Render($$"""
            ## Chart

            ```plotance
            format: {{format}}
            query: |
              SELECT c, {{expression}} AS v
              FROM (VALUES ('a', 1), ('a', 2), ('b', 3)) t(c, x)
              GROUP BY c
              ORDER BY c
            ```
            """);

        var slide = Assert.Single(PlotanceRunner.Slides(document));
        var chartSpace = Assert
            .Single(PlotanceRunner.Charts(slide))
            .ChartSpace!;
        var values = Assert.Single(chartSpace.Descendants<C.Values>());

        Assert.NotNull(values.GetFirstChild<C.NumberReference>());
        Assert.Single(chartSpace.Descendants<C.CategoryAxis>());

        var valueAxis = Assert.Single(chartSpace.Descendants<C.ValueAxis>());
        var minimum = valueAxis.Scaling?.GetFirstChild<C.MinAxisValue>();

        if (zeroMinimum)
        {
            Assert.Equal(0, minimum?.Val?.Value);
        }
        else
        {
            Assert.Null(minimum);
        }
    }

    /// <summary>
    /// HUGEINT values are rendered as numbers in scatter charts.
    /// </summary>
    [Fact]
    public void Render_WithIntegerValuesInScatterChart_RendersNumbers()
    {
        using var document = _runner.Render("""
            ## Chart

            ```plotance
            format: scatter
            query: |
              SELECT x, sum(y) AS v
              FROM (VALUES (1, 1), (1, 2), (2, 3)) t(x, y)
              GROUP BY x
              ORDER BY x
            ```
            """);

        var slide = Assert.Single(PlotanceRunner.Slides(document));
        var chartSpace = Assert
            .Single(PlotanceRunner.Charts(slide))
            .ChartSpace!;
        var xValues = Assert.Single(chartSpace.Descendants<C.XValues>());
        var yValues = Assert.Single(chartSpace.Descendants<C.YValues>());

        Assert.NotNull(xValues.GetFirstChild<C.NumberReference>());
        Assert.NotNull(yValues.GetFirstChild<C.NumberReference>());
        Assert.Equal(2, chartSpace.Descendants<C.ValueAxis>().Count());
    }
}
