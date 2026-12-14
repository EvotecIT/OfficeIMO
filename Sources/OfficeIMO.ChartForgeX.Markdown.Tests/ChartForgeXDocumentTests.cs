using System.Text;
using System.Xml.Linq;
using global::ChartForgeX.Diagnostics;
using global::ChartForgeX.Markup;
using global::ChartForgeX.Raster;
using OfficeIMO.Markdown;
using OfficeIMO.MarkdownRenderer;
using OfficeIMO.Word.Markdown;
using Xunit;

namespace OfficeIMO.ChartForgeX.Markdown.Tests;

public sealed class ChartForgeXDocumentTests {
    [Theory]
    [InlineData("chart", "type bar\nlabels Orders Returns\nvalues 12 3", "Orders")]
    [InlineData("topology", "node api \"Orders API\" kind:service", "Orders API")]
    [InlineData("architecture", "user client \"Customer\"\nservice api \"Orders\"\nclient -> api \"HTTPS\"", "Customer")]
    [InlineData("sequence", "actor buyer \"Buyer\"\nparticipant api \"Orders\"\nmessage buyer -> api \"Submit\"", "Submit")]
    [InlineData("timeline", "item \"Design\" 2026-01-01 2026-01-07", "Design")]
    [InlineData("flow", "start intake \"Intake\"", "Intake")]
    [InlineData("table", "columns:\n| id | label | type |\n| --- | --- | --- |\n| team | Team | text |\n\nrows:\n| team |\n| --- |\n| Operations |", "Operations")]
    public void NativeFencePreservesItsContentInTheEmbeddedSvg(string kind, string body, string expected) {
        var document = MarkdownDocument.Parse($"~~~chartforgex {kind} v1 {{#summary title=\"Summary\"}}\n{body}\n~~~");
        var diagnostics = new List<MarkupDiagnostic>();
        ChartForgeXMarkdownAdapter.Materialize(document, diagnostic: diagnostics.Add);
        Assert.DoesNotContain(diagnostics, item => item.Severity == VisualDiagnosticSeverity.Error);
        var image = Assert.Single(document.DescendantObjectsOfType<ImageBlock>());
        Assert.StartsWith("data:image/svg+xml;base64,", image.Path);
        var svg = XDocument.Parse(Encoding.UTF8.GetString(Convert.FromBase64String(image.Path.Split(',')[1])));
        Assert.Contains(expected, svg.Root!.Value);
    }

    [Theory]
    [InlineData("title Empty", 3)]
    [InlineData("node api \"API\"\nedge api -> missing", 4)]
    public void InvalidTopologyKeepsTheOriginalAndAllowsLaterImages(string source, int line) {
        var document = MarkdownDocument.Parse($"# Report\n\n~~~chartforgex topology v1\n{source}\n~~~\n\n~~~chartforgex chart v1 {{type=bar}}\nlabels North South\nvalues 4 2\n~~~");
        var diagnostics = new List<MarkupDiagnostic>();
        ChartForgeXMarkdownAdapter.Materialize(document, diagnostic: diagnostics.Add);
        Assert.Equal(source, Assert.Single(document.DescendantObjectsOfType<CodeBlock>()).Content.TrimEnd());
        Assert.Single(document.DescendantObjectsOfType<ImageBlock>());
        Assert.Contains(diagnostics, d => d.Severity == VisualDiagnosticSeverity.Error && d.Line == line);
    }

    [Fact]
    public void MixedReportKeepsInvalidFenceAndEmbedsSupportedVisualsInWordAndHtml() {
        const string input = """
            > ~~~chartforgex chart v1 {type=bar}
            > labels North South
            > values 12 3
            > ~~~

            ~~~chartforgex chart v2
            values 999
            ~~~

            ~~~mermaid
            flowchart LR
            A --> B
            ~~~
            """;
        var diagnostics = new List<MarkupDiagnostic>();
        var reader = MarkdownLoadOptions.CreateOfficeIMOProfile();
        reader.DocumentTransforms.Add(ChartForgeXMarkdownAdapter.CreateTransform(ChartForgeXMarkdownImageFormat.Png, diagnostics.Add));
        reader.DocumentTransforms.Add(MermaidMarkdownAdapter.CreateTransform());
        var document = MarkdownDocument.Parse(input, reader);
        var failed = Assert.Single(document.DescendantObjectsOfType<CodeBlock>());
        Assert.Contains("values 999", failed.Content);
        Assert.Equal(6, Assert.Single(diagnostics, d => d.Severity == VisualDiagnosticSeverity.Error).Line);
        var png = Assert.Single(document.DescendantObjectsOfType<ImageBlock>(), i => i.Path.StartsWith("data:image/png;base64,", StringComparison.Ordinal));
        Assert.True(RasterImageDecoder.Decode(Convert.FromBase64String(png.Path.Split(',')[1])).Width > 0);
        using var word = document.ToWord(new MarkdownWordExportOptions { ImageLayout = { FitMode = WordMarkdownImageFitMode.ContextContentWidth } });
        Assert.Equal(2, word.Images.Count);

        var options = new MarkdownRendererOptions();
        MermaidMarkdownAdapter.ConfigureHtml(options);
        ChartForgeXMarkdownAdapter.ConfigureHtml(options);
        var html = MarkdownRenderer.MarkdownRenderer.RenderBodyHtml(input, options);
        Assert.Contains("officeimo-chartforgex", html);
        Assert.Contains("officeimo-mermaid", html);
        Assert.Contains("values 999", html);
    }
}
