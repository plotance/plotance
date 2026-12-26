// SPDX-FileCopyrightText: 2026 Plotance contributors <https://plotance.github.io/>
//
// SPDX-License-Identifier: MIT

using DocumentFormat.OpenXml.Packaging;
using Plotance.Tests.TestHelpers;
using D = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace Plotance.Tests.Renderers.PowerPoint;

/// <summary>Tests for query blocks with <c>format: none</c>.</summary>
[Collection(nameof(QueryProcessorCollection))]
public sealed class FormatNoneTests : IDisposable
{
    private readonly PlotanceRunner _runner = new();

    public void Dispose() => _runner.Dispose();

    private const string NoneBlock = """
        ```plotance
        format: none
        query: CREATE TABLE t AS SELECT 42 AS answer
        ```
        """;

    private const string TableBlock = """
        ```plotance
        format: table
        query: SELECT * FROM t
        ```
        """;

    /// <summary>
    /// Returns the positions and sizes of the graphic frames.
    /// </summary>
    private static IReadOnlyList<(long X, long Y, long Width, long Height)>
        Frames(SlidePart slidePart)
        => slidePart
            .Slide!
            .Descendants<P.GraphicFrame>()
            .Select(frame => frame.Transform!)
            .Select(
                transform => (
                    transform.Offset!.X!.Value,
                    transform.Offset!.Y!.Value,
                    transform.Extents!.Cx!.Value,
                    transform.Extents!.Cy!.Value
                )
            )
            .ToList();

    [Fact]
    public void Render_WithTableOnNextSlide_RendersTable()
    {
        using var document = _runner.Render($"""
            ## A

            {NoneBlock}

            ## B

            {TableBlock}
            """);

        var slides = PlotanceRunner.Slides(document);

        Assert.Equal(2, slides.Count);
        Assert.Empty(PlotanceRunner.TableCells(slides[0]));
        Assert.Equal(
            [["answer"], ["42"]],
            PlotanceRunner.TableCells(slides[1])
        );
    }

    [Fact]
    public void Render_WithTableOnSameSlide_RendersTable()
    {
        using var document = _runner.Render($"""
            ## A

            {NoneBlock}

            {TableBlock}
            """);

        var slide = Assert.Single(PlotanceRunner.Slides(document));

        Assert.Equal(
            [["answer"], ["42"]],
            PlotanceRunner.TableCells(slide)
        );
    }

    /// <summary>
    /// A block with <c>format: none</c> is not counted as a column, so the
    /// layout is the same as without the block.
    /// </summary>
    [Fact]
    public void Render_WithColumns_DoesNotCountNoneBlock()
    {
        const string Columns = "<?plotance columns: 1:2 ?>";

        using var withNone = _runner.Render($"""
            ## A

            {Columns}

            {NoneBlock}

            {TableBlock}

            {TableBlock}
            """);
        using var withoutNone = _runner.Render($"""
            ## A

            {Columns}

            ```plotance
            format: table
            query: CREATE TABLE t AS SELECT 42 AS answer; SELECT * FROM t
            ```

            {TableBlock}
            """);

        var frames = Frames(Assert.Single(PlotanceRunner.Slides(withNone)));

        Assert.Equal(2, frames.Count);
        Assert.True(frames[0].Width < frames[1].Width);
        Assert.Equal(
            frames,
            Frames(Assert.Single(PlotanceRunner.Slides(withoutNone)))
        );
    }

    /// <summary>
    /// Options specified alongside a query apply only to that block, so
    /// <c>format: none</c> does not apply to the following blocks.
    /// </summary>
    [Fact]
    public void Render_WithFollowingBlockWithoutFormat_RendersDefaultChart()
    {
        using var document = _runner.Render($"""
            ## A

            {NoneBlock}

            ## B

            ```plotance
            query: SELECT 'a' AS category, answer FROM t
            ```
            """);

        var slides = PlotanceRunner.Slides(document);

        Assert.Equal(2, slides.Count);
        Assert.Empty(PlotanceRunner.Charts(slides[0]));
        Assert.Single(PlotanceRunner.Charts(slides[1]));
    }

    /// <summary>
    /// <c>format: none</c> in a block without queries still applies to the
    /// following blocks, like other options.
    /// </summary>
    [Fact]
    public void Render_WithFormatNoneWithoutQuery_HidesFollowingBlocks()
    {
        using var document = _runner.Render("""
            ## A

            ```plotance
            format: none
            ```

            ```plotance
            query: SELECT 1 AS x
            ```

            ## B

            ```plotance
            format: table
            query: SELECT 2 AS y
            ```
            """);

        var slides = PlotanceRunner.Slides(document);

        Assert.Equal(2, slides.Count);
        Assert.Empty(PlotanceRunner.TableCells(slides[0]));
        Assert.Empty(PlotanceRunner.Charts(slides[0]));
        Assert.Equal([["y"], ["2"]], PlotanceRunner.TableCells(slides[1]));
    }
}
