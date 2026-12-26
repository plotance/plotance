// SPDX-FileCopyrightText: 2026 Plotance contributors <https://plotance.github.io/>
//
// SPDX-License-Identifier: MIT

using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using Markdig.Syntax;
using Plotance.Models;
using Plotance.Renderers.PowerPoint;
using Plotance.Renderers.Query;
using D = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace Plotance.Tests.TestHelpers;

/// <summary>
/// The collection for tests that run the query processor. The query processor
/// changes the current directory of the process while processing a file, so
/// these tests must not run in parallel with each other.
/// </summary>
[CollectionDefinition(
    nameof(QueryProcessorCollection),
    DisableParallelization = true
)]
public class QueryProcessorCollection
{
}

/// <summary>
/// Runs Plotance on Markdown sources written to a temporary directory, through
/// DuckDB and optionally through the PowerPoint renderer.
/// </summary>
public sealed class PlotanceRunner : IDisposable
{
    /// <summary>The name of the Markdown file written by the runner.</summary>
    public const string FileName = "test.md";

    /// <summary>The temporary directory holding the input files.</summary>
    public string Directory { get; }

    public PlotanceRunner()
    {
        Directory = System.IO.Path.Combine(
            System.IO.Path.GetTempPath(),
            "plotance-tests-" + Guid.NewGuid().ToString("N")
        );
        System.IO.Directory.CreateDirectory(Directory);
    }

    /// <summary>Returns the full path of a file in the directory.</summary>
    public string PathOf(string fileName)
        => System.IO.Path.Combine(Directory, fileName);

    /// <summary>Writes a file into the directory.</summary>
    public void WriteFile(string fileName, string content)
        => File.WriteAllText(PathOf(fileName), content);

    /// <summary>
    /// Writes the Markdown source to <see cref="FileName"/> and processes it
    /// with the query processor.
    /// </summary>
    public QueryProcessorResult Process(
        string markdown,
        IReadOnlyDictionary<string, string>? variables = null
    )
    {
        WriteFile(FileName, markdown);

        return QueryProcessor.Process(
            Directory,
            PathOf(FileName),
            variables ?? new Dictionary<string, string>()
        );
    }

    /// <summary>
    /// Processes the Markdown source and returns the exception thrown by the
    /// query processor.
    /// </summary>
    public PlotanceException ProcessExpectingError(
        string markdown,
        IReadOnlyDictionary<string, string>? variables = null
    )
        => Assert.Throws<PlotanceException>(() => Process(markdown, variables));

    /// <summary>
    /// Processes the Markdown source and renders the result to a
    /// presentation. Fails if the presentation has validation errors.
    /// </summary>
    public PresentationDocument Render(
        string markdown,
        IReadOnlyDictionary<string, string>? variables = null
    )
    {
        var result = Process(markdown, variables);
        using var template = PresentationDocument.Create(
            new MemoryStream(),
            PresentationDocumentType.Presentation
        );

        PowerPointRenderer.Quiet = true;
        Spreadsheets.Quiet = true;

        var document = PowerPointRenderer.Render(
            template,
            variables ?? new Dictionary<string, string>(),
            result.Blocks
        );
        var errors = new OpenXmlValidator(FileFormatVersions.Microsoft365)
            .Validate(document)
            .Select(error =>
                $"{error.Part?.Uri} {error.Path?.XPath}: {error.Description}"
            )
            .ToList();

        Assert.Empty(errors);

        return document;
    }

    /// <summary>
    /// Returns the query result sets attached to the blocks, in the order of
    /// the blocks.
    /// </summary>
    public static IReadOnlyList<QueryResultSet> QueryResults(
        QueryProcessorResult result
    )
        => result
            .Blocks
            .SelectMany(
                block => block.GetData("query_results")
                    as IReadOnlyList<QueryResultSet>
                    ?? []
            )
            .ToList();

    /// <summary>Returns the slide parts in the order of the slides.</summary>
    public static IReadOnlyList<SlidePart> Slides(PresentationDocument document)
    {
        var presentationPart = document.PresentationPart
            ?? throw new InvalidOperationException("No presentation part.");
        var slideIds = presentationPart
            .Presentation!
            .SlideIdList?
            .Elements<P.SlideId>()
            ?? [];

        return slideIds
            .Select(
                slideId => (SlidePart)presentationPart.GetPartById(
                    slideId.RelationshipId!.Value!
                )
            )
            .ToList();
    }

    /// <summary>Returns the texts of the text runs in a slide.</summary>
    public static IReadOnlyList<string> Texts(SlidePart slidePart)
        => slidePart
            .Slide!
            .Descendants<D.Text>()
            .Select(text => text.Text)
            .ToList();

    /// <summary>
    /// Returns the texts of the cells of the tables in a slide, row by row.
    /// </summary>
    public static IReadOnlyList<IReadOnlyList<string>> TableCells(
        SlidePart slidePart
    )
        => slidePart
            .Slide!
            .Descendants<D.TableRow>()
            .Select(
                row => (IReadOnlyList<string>)row
                    .Elements<D.TableCell>()
                    .Select(
                        cell => string.Join(
                            "\n",
                            cell
                                .Descendants<D.Paragraph>()
                                .Select(
                                    paragraph => string.Concat(
                                        paragraph
                                            .Descendants<D.Text>()
                                            .Select(text => text.Text)
                                    )
                                )
                        )
                    )
                    .ToList()
            )
            .ToList();

    /// <summary>Returns the chart parts of a slide.</summary>
    public static IReadOnlyList<ChartPart> Charts(SlidePart slidePart)
        => slidePart.ChartParts.ToList();

    public void Dispose()
    {
        try
        {
            System.IO.Directory.Delete(Directory, true);
        }
        catch (IOException)
        {
            // DuckDB may still hold a database file on some platforms.
        }
    }
}
