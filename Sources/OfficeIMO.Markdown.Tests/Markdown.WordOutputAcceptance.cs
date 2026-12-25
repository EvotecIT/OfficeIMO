using OfficeIMO.Drawing;
using OfficeIMO.Word;
using OfficeIMO.Word.Markdown;
using Xunit;

namespace OfficeIMO.Markdown.Tests;

public sealed class WordMarkdownOutputAcceptanceTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void OmittedRunningContentRemainsVisibleToLossAcceptance(bool include) {
        using var word = WordDocument.Create();
        word.PageSetup.Header.AddParagraph("Header content");
        word.PageSetup.Footer.AddParagraph("Footer content");
        word.AddParagraph("Body content");
        var options = new WordMarkdownExportOptions { IncludeHeadersAndFootersAsSemanticBlocks = include };
        using var markdown = word.ToMarkdown(options, out OfficeConversionReport report);
        Assert.Equal(!include, report.Diagnostics.Any(d => d.LossKind == OfficeConversionLossKind.Omission));
        Assert.Equal(include, markdown.ToMarkdown().Contains("Header content", StringComparison.Ordinal));
        if (!include) {
            options.LossPolicy = OfficeLossPolicy.Fail;
            Assert.Throws<OfficeConversionException>(() => word.ToMarkdown(options));
        }
    }

    [Fact]
    public void ExplicitPageBreakOmissionStillProducesALossReport() {
        using var word = WordDocument.Create(); word.AddParagraph("Before"); word.AddPageBreak(); word.AddParagraph("After");
        using var markdown = word.ToMarkdown(new WordMarkdownExportOptions { PageBreakMode = WordMarkdownPageBreakMode.Omit }, out var report);
        Assert.Contains(report.Diagnostics, d => d.LossKind == OfficeConversionLossKind.Omission && d.Location == "PageBreak");
        Assert.Throws<OfficeConversionException>(() => word.ToMarkdown(new WordMarkdownExportOptions { PageBreakMode = WordMarkdownPageBreakMode.Omit, LossPolicy = OfficeLossPolicy.Fail }));
    }

    [Fact]
    public void OmittedUnsupportedContentIsReported() {
        using var word = WordDocument.Create();
        word.AddShape(OfficePresetShapeType.Rectangle, OfficeIMO.OfficeLength.Points(60), OfficeIMO.OfficeLength.Points(30), new WordShapeOptions { Vml = true });
        var options = new WordMarkdownExportOptions();
        using var markdown = word.ToMarkdown(options, out var report);
        Assert.Contains(report.Diagnostics, d => d.LossKind == OfficeConversionLossKind.Omission && d.Location == "shape");
        options.LossPolicy = OfficeLossPolicy.Fail;
        Assert.Throws<OfficeConversionException>(() => word.ToMarkdown(options));
    }

    [Theory]
    [InlineData(OfficeChartType.ColumnClustered)]
    [InlineData(OfficeChartType.Funnel)]
    public void ChartsAndSmartArtKeepTheirWords(OfficeChartType type) {
        using var word = WordDocument.Create();
        word.AddChart(type, new OfficeChartData(new[] { "North", "South" }, new[] { new OfficeSeries("Orders", new double[] { 10, 20 }) }),
            new WordChartOptions { Title = "Sales" });
        WordSmartArt diagram = word.AddSmartArt(WordSmartArtType.BasicProcess);
        diagram.SetNodeText(0, "Plan");
        diagram.AddNode("Build");

        using var markdown = word.ToMarkdown(new WordMarkdownExportOptions { UnsupportedContent = OfficeUnsupportedContentMode.Keep }, out var report);
        string text = markdown.ToMarkdown();
        string chunks = string.Concat(word.ExtractMarkdownChunks().Select(chunk => chunk.Markdown));

        foreach (string shown in new[] { "Sales", "Series: Orders", "Categories: North; South", "- Plan", "- Build" }) {
            Assert.Contains(shown, text);
            Assert.Contains(shown, chunks);
        }
        Assert.DoesNotContain("Unsupported Word content", text);
        Assert.Equal(new[] { "SmartArt", "chart" }, report.Diagnostics.Where(d => d.LossKind == OfficeConversionLossKind.Omission)
            .Select(d => d.Location).OrderBy(location => location, StringComparer.Ordinal));
    }

    [Fact]
    public void OmittedCommentsAndRebuiltTablesOfContentsAreReported() {
        using var word = WordDocument.Create();
        word.AddTableOfContents();
        word.AddParagraph("Body").AddComment("Reviewer", "R", "Check this");

        using var markdown = word.ToMarkdown(new WordMarkdownExportOptions(), out var report);

        Assert.Contains(report.Diagnostics, d => d.LossKind == OfficeConversionLossKind.Omission && d.Location == "Comments");
        Assert.Contains(report.Diagnostics, d => d.LossKind == OfficeConversionLossKind.Approximation && d.Location == "TableOfContents");
    }

    [Fact]
    public void LossRejectionDoesNotCreateFileImageDestinations() {
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-markdown-image-acceptance-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            using var word = WordDocument.Create();
            word.PageSetup.Header.AddParagraph("Omitted running content");
            byte[] png = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=");
            using (var source = new MemoryStream(png)) word.AddParagraph().AddImage(source, width: OfficeIMO.OfficeLength.Pixels(32), height: OfficeIMO.OfficeLength.Pixels(32), new OfficeIMO.Word.WordImageOptions { FileName = "embedded.png" });
            string output = Path.Combine(directory, "report.md"), images = Path.Combine(directory, "images");
            File.WriteAllText(output, "original markdown");
            Assert.Throws<OfficeConversionException>(() => word.SaveAsMarkdown(output, new WordMarkdownExportOptions {
                LossPolicy = OfficeLossPolicy.Fail, ImageExportMode = OfficeImageExportMode.Files, ImageDirectory = images
            }));
            Assert.False(Directory.Exists(images)); Assert.Equal("original markdown", File.ReadAllText(output));
        } finally { Directory.Delete(directory, true); }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task LossRejectionPreservesMainOutputAndExistingSidecars(bool asynchronous) {
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-markdown-acceptance-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            using var word = WordDocument.Create();
            var chart = word.AddChart(OfficeIMO.OfficeChartType.BarClustered,
                new OfficeIMO.OfficeChartData(new List<string> { "Q1", "Q2" }, new[] {
                    new OfficeIMO.OfficeSeries("Series", new double[] { 10, 20 }) { Color = OfficeColor.CornflowerBlue }
                }),
                new WordChartOptions { Title = "Chart", Width = OfficeIMO.OfficeLength.Pixels(400), Height = OfficeIMO.OfficeLength.Pixels(240) });
            string output = Path.Combine(directory, "report.md"), assets = Path.Combine(directory, "report.assets");
            Directory.CreateDirectory(assets);
            string sidecar = Path.Combine(assets, "01-chart.svg");
            File.WriteAllText(output, "original markdown"); File.WriteAllText(sidecar, "original asset");
            var options = new WordMarkdownExportOptions { VisualFallbackMode = WordMarkdownVisualFallbackMode.SvgFile, LossPolicy = OfficeLossPolicy.Fail };
            if (asynchronous) await Assert.ThrowsAsync<OfficeConversionException>(() => word.SaveAsMarkdownAsync(output, options));
            else Assert.Throws<OfficeConversionException>(() => word.SaveAsMarkdown(output, options));
            Assert.Equal("original markdown", File.ReadAllText(output)); Assert.Equal("original asset", File.ReadAllText(sidecar));
            Assert.Single(Directory.GetFiles(assets));
        } finally { Directory.Delete(directory, true); }
    }
}
