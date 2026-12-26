// SPDX-FileCopyrightText: 2026 Plotance contributors <https://plotance.github.io/>
//
// SPDX-License-Identifier: MIT

using Plotance.Tests.TestHelpers;

namespace Plotance.Tests.Renderers.PowerPoint;

/// <summary>
/// Tests for link reference definitions, which are not rendered.
/// </summary>
[Collection(nameof(QueryProcessorCollection))]
public sealed class LinkReferenceDefinitionTests : IDisposable
{
    private readonly PlotanceRunner _runner = new();

    public void Dispose() => _runner.Dispose();

    [Theory]
    [InlineData("[a]: https://example.org\n\ntext [a]")]
    [InlineData("text [a]\n\n[a]: https://example.org")]
    [InlineData("> [a]: https://example.org\n> text [a]")]
    [InlineData("> text [a]\n>\n> [a]: https://example.org")]
    [InlineData("- [a]: https://example.org\n- text [a]")]
    [InlineData("- text [a]\n\n  [a]: https://example.org")]
    public void Render_WithLinkReferenceDefinition_RendersOnlyText(
        string markdown
    )
    {
        using var document = _runner.Render($"## Title\n\n{markdown}\n");

        var slide = Assert.Single(PlotanceRunner.Slides(document));

        // "‹#›" is the slide number.
        Assert.Equal(
            ["Title", "‹#›", "text ", "a"],
            PlotanceRunner.Texts(slide)
        );
    }
}
