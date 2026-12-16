using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using global::ChartForgeX.Diagnostics;
using global::ChartForgeX.Drawio;
using global::ChartForgeX.Markup;
using global::ChartForgeX.Raster;
using OfficeIMO.ChartForgeX;
using OfficeIMO.ChartForgeX.Markdown;
using OfficeIMO.Markdown;
using OfficeIMO.Markdown.Pdf;
using OfficeIMO.MarkdownRenderer;
using OfficeIMO.Pdf;
using OfficeIMO.Visio;
using OfficeIMO.Word;
using OfficeIMO.Word.Markdown;
using StaticMarkdownRenderer = OfficeIMO.MarkdownRenderer.MarkdownRenderer;
using Xunit;
using OfficeIMO.Visio.ChartForgeX;
using OfficeIMO.Word.ChartForgeX;
using OfficeIMO.Pdf.ChartForgeX;

namespace OfficeIMO.ChartForgeX.Markdown.Tests;

public sealed class DrawioOfficeTests {
    [Fact]
    public void StandaloneFileRetainsLabelsAndGeometryInWordAndVectorPdf() {
        var rendered = ParseFixture().Pages.Single(page => page.Id == "review").Render();
        var placement = rendered.Artifact.ToOfficeVisual(new OfficeVisualConversionOptions {
            Width = OfficeLength.Points(360),
            SvgPolicy = OfficeVisualSvgPolicy.PreserveVector,
            LossPolicy = OfficeLossPolicy.Fail
        });
        Assert.True(placement.Report.IsVector);
        Assert.False(placement.Report.UsedRasterFallback);

        using var wordBytes = new MemoryStream();
        using (WordDocument word = WordDocument.Create()) {
            word.AddParagraph().AddVisualArtifact(placement);
            word.Save(wordBytes);
        }

        Assert.Empty(WordSchemaChecks.ValidatePackage(wordBytes.ToArray()));
        wordBytes.Position = 0;
        using (WordDocument reopenedWord = WordDocument.Load(wordBytes)) {
            var image = Assert.Single(reopenedWord.Images);
            Assert.False(image.IsExternal);
            Assert.Contains("Review steps", Assert.IsType<string>(image.AltText));
            Assert.Equal(360, image.Width!.Value.ToPoints(), precision: 2);
            Assert.True(image.Height!.Value.ToPoints() < image.Width.Value.ToPoints());
        }

        using (var zip = new ZipArchive(new MemoryStream(wordBytes.ToArray()), ZipArchiveMode.Read)) {
            var svg = Assert.Single(zip.Entries, entry => entry.FullName.EndsWith(".svg", StringComparison.OrdinalIgnoreCase));
            using var svgStream = svg.Open();
            var document = XDocument.Load(svgStream);
            Assert.Contains("Receive request", document.Root!.Value);
            Assert.Contains("Approve request", document.Root.Value);
            Assert.DoesNotContain("Overview label", document.Root.Value);
            var png = Assert.Single(zip.Entries, entry => entry.FullName.EndsWith(".png", StringComparison.OrdinalIgnoreCase));
            using var pngStream = png.Open();
            using var pngBytes = new MemoryStream();
            pngStream.CopyTo(pngBytes);
            var fallback = RasterImageDecoder.Decode(pngBytes.ToArray());
            Assert.True(fallback.Width > fallback.Height);
            Assert.True(fallback.Height > 0);
        }

        using PdfDocument output = PdfDocument.Create(_ => { });
        output.AddVisualArtifact(placement);
        using var pdfBytes = new MemoryStream(output.ToBytes());
        using PdfDocument reopenedPdf = PdfDocument.Load(pdfBytes);
        string text = Assert.Single(reopenedPdf.Pages).ExtractText();
        Assert.Contains("Receive request", text);
        Assert.Contains("Approve request", text);
        Assert.DoesNotContain("Overview label", text);
        Assert.Empty(reopenedPdf.Images.Extract());
    }

    [Fact]
    public void DrawioFencesSelectPagesAndKeepFailedSourceWithMarkdownLocations() {
        const string unsupported = "~~~drawio\n<not-drawio />\n~~~";
        const string otherLanguage = "~~~csharp\nthrow;\n~~~";
        string selected = Fence("drawio page=\"Review steps\"");
        string nested = string.Join("\n", selected.Split('\n').Select(line => "> " + line));
        string input = "# Review\n\n" + nested + "\n\n" + otherLanguage + "\n\n" + unsupported;
        var document = MarkdownDocument.Parse(input);
        var selectedFence = document.DescendantObjectsOfType<CodeBlock>().First();
        selectedFence.Caption = "Review workflow";
        var diagnostics = new List<MarkupDiagnostic>();

        DrawioMarkdownAdapter.Materialize(document, diagnostic: diagnostics.Add);

        var image = Assert.Single(document.DescendantObjectsOfType<ImageBlock>());
        Assert.Contains("Review steps", image.PlainAltText);
        Assert.Equal("Review workflow", image.Caption);
        string embeddedSvg = ReadEmbeddedSvg(image.Path);
        Assert.Contains("Approve request", embeddedSvg);
        Assert.DoesNotContain("Overview label", embeddedSvg);
        Assert.Contains(document.DescendantObjectsOfType<CodeBlock>(), block => block.Language == "csharp");
        var failed = Assert.Single(document.DescendantObjectsOfType<CodeBlock>(), block => block.Language == "drawio");
        Assert.Contains("<not-drawio />", failed.Content);
        var error = Assert.Single(diagnostics, item => item.Severity == VisualDiagnosticSeverity.Error);
        Assert.Equal("UnsupportedRoot", error.Code);
        Assert.Equal(failed.ContentSourceSpan!.Value.StartLine, error.Line);

        using var pdfBytes = new MemoryStream();
        document.SaveAsPdf(pdfBytes);
        pdfBytes.Position = 0;
        using var reopenedPdf = PdfDocument.Load(pdfBytes);
        string renderedText = string.Join("\n", reopenedPdf.Pages.Select(page => page.ExtractText()));
        Assert.Contains("Receive request", renderedText);
        Assert.Contains("Approve request", renderedText);
        Assert.DoesNotContain("Overview label", renderedText);
        Assert.Empty(reopenedPdf.Images.Extract());

        var reader = MarkdownLoadOptions.CreateOfficeIMOProfile();
        reader.DocumentTransforms.Add(DrawioMarkdownAdapter.CreateTransform(OfficeImageExportFormat.Png));
        using var word = MarkdownDocument.Parse(selected, reader).ToWord(new MarkdownWordExportOptions { ImageLayout = { FitMode = WordMarkdownImageFitMode.ContextContentWidth } });
        var png = Assert.Single(word.Images);
        Assert.Equal("image/png", png.ContentType);
        Assert.Contains("Review steps", Assert.IsType<string>(png.AltText));
    }

    [Fact]
    public void DrawioFencesKeepTheirSourceWhenRenderingExceedsTheCaptionLimit() {
        string longCaption = new('A', 8193);
        string fence = Fence("drawio page=review").Replace("Approve request", longCaption);
        string input = "# Draw.io report\n\n" + fence + "\n\nContinued.";
        var diagnostics = new List<MarkupDiagnostic>();
        var document = MarkdownDocument.Parse(input);
        var original = Assert.Single(document.DescendantObjectsOfType<CodeBlock>());

        DrawioMarkdownAdapter.Materialize(document, diagnostic: diagnostics.Add);

        Assert.Same(original, Assert.Single(document.DescendantObjectsOfType<CodeBlock>()));
        Assert.Empty(document.DescendantObjectsOfType<ImageBlock>());
        var error = Assert.Single(diagnostics);
        Assert.Equal("RenderLimitExceeded", error.Code);
        Assert.Equal(VisualDiagnosticSeverity.Error, error.Severity);
        Assert.Equal(original.ContentSourceSpan!.Value.StartLine, error.Line);

        var options = new MarkdownRendererOptions();
        diagnostics.Clear();
        DrawioMarkdownAdapter.ConfigureHtml(options, diagnostics.Add);
        string html = StaticMarkdownRenderer.RenderBodyHtml(input, options);
        Assert.Contains("language-drawio", html);
        Assert.Contains(longCaption, html);
        Assert.Contains("Continued.", html);
        Assert.DoesNotContain("officeimo-drawio", html);
        Assert.Equal("RenderLimitExceeded", Assert.Single(diagnostics).Code);
    }

    [Fact]
    public void DrawioHtmlRegistrationCoexistsWithMermaidAndRequiresAMultiPageSelection() {
        var options = new MarkdownRendererOptions();
        options.Mermaid.Enabled = true;
        var diagnostics = new List<MarkupDiagnostic>();
        DrawioMarkdownAdapter.ConfigureHtml(options, diagnostics.Add);
        DrawioMarkdownAdapter.ConfigureHtml(options, diagnostics.Add);
        Assert.True(options.Mermaid.Enabled);
        MermaidMarkdownAdapter.ConfigureHtml(options, diagnostics.Add);

        string input = Fence("drawio page=review") + "\n\n" + Fence("drawio") +
            "\n\n~~~mermaid title=\"Mermaid sample\"\nflowchart LR\nA --> B\n~~~";
        string html = StaticMarkdownRenderer.RenderBodyHtml(input, options);
        Assert.Contains("class=\"officeimo-drawio\"", html);
        Assert.Contains("class=\"officeimo-mermaid\"", html);
        Assert.Contains("language-drawio", html);
        Assert.DoesNotContain("<mxfile", html);
        Assert.Equal("DRAWIO_PAGE_REQUIRED", Assert.Single(diagnostics, item => item.Severity == VisualDiagnosticSeverity.Error).Code);
    }

    [Fact]
    public void DrawioTopologyRemainsEditableAndGluedAfterVisioSaveAndReload() {
        var rendered = ParseFixture().Pages.Single(page => page.Id == "review").Render();
        var envelope = rendered.Topology.ToInterchangeEnvelope();
        var route = Assert.Single(envelope.Edges).ResolvedRoute;
        const double pixelsPerInch = 96;
        var visio = envelope.ToVisio(new OfficeVisioVisualOptions {
            Dpi = pixelsPerInch,
            PageName = "Review steps",
            LayoutMode = OfficeVisioVisualLayoutMode.Preserve
        });
        Assert.True(visio.Report.AllProjectedObjectsEditable);
        Assert.DoesNotContain(visio.Report.Diagnostics, item => item.Code == OfficeDiagnosticCodes.LayoutRecomputed);

        string file = Path.Combine(Path.GetTempPath(), "OfficeIMO-drawio-" + Guid.NewGuid().ToString("N") + ".vsdx");
        try {
            visio.Document.Save(file);
            Assert.Empty(VisioValidator.Validate(file));
            var page = Assert.Single(VisioDocument.Load(file).Pages);
            var from = Assert.Single(page.Shapes, item => item.Text == "Receive request");
            var to = Assert.Single(page.Shapes, item => item.Text == "Approve request");
            Assert.Equal("Ellipse", from.MasterNameU);
            Assert.True(from.PinX.ToInches() < to.PinX.ToInches());
            Assert.True(from.PinY.ToInches() > to.PinY.ToInches());
            var connector = Assert.Single(page.Connectors);
            Assert.Same(from, connector.StartShape);
            Assert.Same(to, connector.EndShape);
            Assert.Equal("Complete", connector.Label);
            Assert.Equal(VisioConnectorRerouteBehavior.Never, connector.RerouteBehavior);
            // The interior samples include each bend, including any rounded corners.
            Assert.Contains(route, point => Math.Abs(point.X - 290) < 0.001 && point.Y < 70);
            Assert.Contains(route, point => Math.Abs(point.X - 290) < 0.001 && point.Y > 170);
            Assert.Equal(route.Count - 2, connector.Waypoints.Count);
            for (int i = 0; i < connector.Waypoints.Count; i++) {
                var point = route[i + 1];
                Assert.Equal(point.X / pixelsPerInch, connector.Waypoints[i].X.ToInches(), precision: 5);
                Assert.Equal((envelope.Height!.Value - point.Y) / pixelsPerInch, connector.Waypoints[i].Y.ToInches(), precision: 5);
            }
        } finally {
            if (File.Exists(file)) File.Delete(file);
        }
    }

    private static DrawioDocument ParseFixture() {
        using var stream = File.OpenRead(FixturePath());
        return DrawioDocument.Load(stream);
    }
    private static string FixturePath() => Path.Combine(AppContext.BaseDirectory, "Fixtures", "review-workflow.drawio");
    private static string Fence(string info) => "~~~" + info + "\n" + File.ReadAllText(FixturePath()).TrimEnd() + "\n~~~";
    private static string ReadEmbeddedSvg(string source) =>
        Encoding.UTF8.GetString(Convert.FromBase64String(source.Substring(source.IndexOf(',') + 1)));
}
