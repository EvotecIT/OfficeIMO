using BenchmarkDotNet.Attributes;
using Markdig;
using Markdig.Extensions.EmphasisExtras;
using OfficeIMO.Html;
using OfficeIMO.Markdown.Html;

namespace OfficeIMO.Markdown.Benchmarks;

/// <summary>
/// Parse and HTML rendering of real documents from this repository in the GitHub Flavored Markdown profile:
/// the root README and the long PDF guide, where per-character parsing work outweighs fixed setup.
/// </summary>
[MemoryDiagnoser]
public class MarkdownRepositoryDocumentBenchmarks {
    private MarkdownLoadOptions _gfmOptions = null!;
    private MarkdownHtmlExportOptions _htmlOptions = null!;
    private Markdig.MarkdownPipeline _markdigPipeline = null!;
    private string _markdown = string.Empty;

    [Params("README.md", "Docs/officeimo.pdf-guide.md")]
    public string Document { get; set; } = string.Empty;

    [GlobalSetup]
    public void Setup() {
        _gfmOptions = MarkdownLoadOptions.CreateGitHubFlavoredMarkdownProfile();
        _htmlOptions = new MarkdownHtmlExportOptions {
            Style = OfficeHtmlStyle.Plain,
            DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None },
            // As Markdig writes it.
            AutoHeadingIdentifiers = false,
            EscapeNonAsciiText = false,
            ArticleClass = null
        };
        // The same extensions the GitHub profile turns on.
        _markdigPipeline = new MarkdownPipelineBuilder()
            .UsePipeTables()
            .UseAutoLinks()
            .UseTaskLists()
            .UseFootnotes()
            .UseEmphasisExtras(EmphasisExtraOptions.Strikethrough)
            .Build();
        _markdown = File.ReadAllText(Path.Combine(RepositoryFiles.Root, Document));
        string html = Gfm_ParseAndToHtml();
        if (html.Length < _markdown.Length / 2 || html.IndexOf("<h1", StringComparison.Ordinal) < 0) {
            throw new InvalidOperationException($"Rendering {Document} produced unexpected HTML ({html.Length} characters).");
        }

        MarkdownBenchmarkValidation.ValidateMeasuredLanes(Document, "GitHub profile", Normalize(html), ("Markdig", Normalize(Markdig_ParseAndToHtml())));
    }

    // Differences in how the same HTML is written: quotes in text, column alignment and a line break between inline elements.
    private static string Normalize(string html) =>
        System.Text.RegularExpressions.Regex.Replace(html, "(</(?:a|code|strong|em)>)\n(?=<(?:a|code|strong|em|img)\\b)", "$1 ")
            .Replace("&#39;", "'")
            .Replace("text-align: right;", "text-align:right").Replace("text-align: center;", "text-align:center").Replace("text-align: left;", "text-align:left");

    [Benchmark(Baseline = true)]
    public string Gfm_ParseAndToHtml() => MarkdownDocument.Parse(_markdown, _gfmOptions).ToHtml(_htmlOptions);

    [Benchmark]
    public MarkdownDocument Gfm_Parse() => MarkdownDocument.Parse(_markdown, _gfmOptions);

    [Benchmark]
    public string Markdig_ParseAndToHtml() => Markdig.Markdown.ToHtml(_markdown, _markdigPipeline);
}

/// <summary>
/// HTML to Markdown on small inputs, where the work done once per conversion is most of the cost.
/// </summary>
[MemoryDiagnoser]
public class HtmlToMarkdownSmallInputBenchmarks {
    private const string Paragraph = "<p>Hello <strong>world</strong>.</p>";
    private string _pictureArticle = string.Empty;

    [GlobalSetup]
    public void Setup() {
        _pictureArticle = File.ReadAllText(Path.Combine(
            RepositoryFiles.Root, "Sources", "OfficeIMO.Markdown.Tests", "Markdown", "Fixtures", "publisher-art-direction-picture-article.html"));
        if (!string.Equals(Paragraph_ToMarkdown().Trim(), "Hello **world**.", StringComparison.Ordinal)) {
            throw new InvalidOperationException("The paragraph converted to unexpected Markdown.");
        }

        if (PictureArticle_ToMarkdown().IndexOf("![Flooded street at dawn](", StringComparison.Ordinal) < 0) {
            throw new InvalidOperationException("The picture article did not convert to a Markdown image.");
        }
    }

    [Benchmark(Baseline = true)]
    public string Paragraph_ToMarkdown() => HtmlConversionDocument.Parse(Paragraph).ToMarkdown().ToMarkdown();

    [Benchmark]
    public string PictureArticle_ToMarkdown() => HtmlConversionDocument.Parse(_pictureArticle).ToMarkdown().ToMarkdown();
}

internal static class RepositoryFiles {
    private static string? _root;

    /// <summary>The repository this benchmark was built from, found by its solution file.</summary>
    internal static string Root => _root ??= Find();

    private static string Find() {
        // Build output can live outside the repository, so the location recorded at build time comes first.
        string? recorded = typeof(RepositoryFiles).Assembly.GetCustomAttributes(typeof(System.Reflection.AssemblyMetadataAttribute), false)
            .Cast<System.Reflection.AssemblyMetadataAttribute>().FirstOrDefault(attribute => attribute.Key == "RepositoryRoot")?.Value;
        if (!string.IsNullOrEmpty(recorded) && File.Exists(Path.Combine(recorded, "OfficeIMO.slnx"))) return recorded!;
        for (DirectoryInfo? directory = new(AppContext.BaseDirectory); directory != null; directory = directory.Parent) {
            if (File.Exists(Path.Combine(directory.FullName, "OfficeIMO.slnx"))) {
                return directory.FullName;
            }
        }

        throw new InvalidOperationException("The repository root (OfficeIMO.slnx) was not found above " + AppContext.BaseDirectory + ".");
    }
}
