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

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void ADamagedChartPartIsReportedAndTheRestIsExported(bool textBeforeChart) {
        using var source = WordDocument.Create();
        source.AddParagraph("Before");
        source.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "North" }, new[] { new OfficeSeries("Orders", new double[] { 10 }) }));
        source.AddParagraph("After");
        using WordDocument word = OfficeIMO.Tests.WordPackageFixture.Edit(source, package => {
            var main = package.MainDocumentPart!;
            using (var part = main.ChartParts.Single().GetStream(FileMode.Create)) {
                byte[] damaged = Encoding.UTF8.GetBytes("<c:chartSpace");
                part.Write(damaged, 0, damaged.Length);
            }
            if (textBeforeChart) {
                var run = main.Document!.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>().Single().Ancestors<DocumentFormat.OpenXml.Wordprocessing.Run>().First();
                run.InsertBeforeSelf(new DocumentFormat.OpenXml.Wordprocessing.Run(new DocumentFormat.OpenXml.Wordprocessing.Text("Lead")));
            }
        });

        using var markdown = word.ToMarkdown(new WordMarkdownExportOptions(), out var report);

        Assert.Contains("Before", markdown.ToMarkdown());
        Assert.Contains("After", markdown.ToMarkdown());
        Assert.Equal(textBeforeChart, markdown.ToMarkdown().Contains("Lead"));
        Assert.Contains(report.Diagnostics, d => d.LossKind == OfficeConversionLossKind.Omission && d.Location == "chart");
        Assert.Contains("After", string.Concat(word.ExtractMarkdownChunks().Select(chunk => chunk.Markdown)));
    }

    [Fact]
    public void AChartDrawnAsAnImageKeepsTheWordsOfTheNextGraphicInItsParagraph() {
        using var source = WordDocument.Create();
        foreach (string title in new[] { "Drawn", "Second" })
            source.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "North" }, new[] { new OfficeSeries("Orders", new double[] { 10 }) }),
                new WordChartOptions { Title = title });
        using WordDocument word = OfficeIMO.Tests.WordPackageFixture.Edit(source, package => {
            var runs = package.MainDocumentPart!.Document!.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>()
                .Select(drawing => drawing.Ancestors<DocumentFormat.OpenXml.Wordprocessing.Run>().First()).ToArray();
            runs[1].Remove();
            runs[0].InsertAfterSelf(runs[1]);
        });

        string markdown = word.ToMarkdown(new WordMarkdownExportOptions { VisualFallbackMode = WordMarkdownVisualFallbackMode.SvgDataUri }).ToMarkdown();

        Assert.Contains("![Drawn](data:image/svg+xml", markdown);
        Assert.Single(System.Text.RegularExpressions.Regex.Matches(markdown, "Series: Orders").Cast<System.Text.RegularExpressions.Match>());
    }

    [Theory]
    [InlineData("hidden")]
    [InlineData("in a field instruction")]
    [InlineData("in the run that starts a field")]
    public void AChartWordDoesNotShowIsLeftOut(string place) {
        using var source = WordDocument.Create();
        source.AddParagraph("Body");
        source.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "North" }, new[] { new OfficeSeries("Orders", new double[] { 10 }) }));
        using WordDocument word = OfficeIMO.Tests.WordPackageFixture.Edit(source, package => {
            var run = package.MainDocumentPart!.Document!.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>().Single().Ancestors<DocumentFormat.OpenXml.Wordprocessing.Run>().First();
            var begin = new DocumentFormat.OpenXml.Wordprocessing.FieldChar { FieldCharType = DocumentFormat.OpenXml.Wordprocessing.FieldCharValues.Begin };
            if (place != "hidden") {
                if (place == "in the run that starts a field") run.PrependChild(begin);
                else run.InsertBeforeSelf(new DocumentFormat.OpenXml.Wordprocessing.Run(begin));
                run.InsertAfterSelf(new DocumentFormat.OpenXml.Wordprocessing.Run(new DocumentFormat.OpenXml.Wordprocessing.FieldChar { FieldCharType = DocumentFormat.OpenXml.Wordprocessing.FieldCharValues.End }));
            } else run.RunProperties = new DocumentFormat.OpenXml.Wordprocessing.RunProperties(new DocumentFormat.OpenXml.Wordprocessing.Vanish());
        });

        Assert.DoesNotContain("Orders", word.ToMarkdown().ToMarkdown());
        Assert.DoesNotContain("Orders", string.Concat(word.ExtractMarkdownChunks().Select(chunk => chunk.Markdown)));
    }

    [Fact]
    public void SmartArtIsReadFromTheBranchWordShows() {
        using var source = WordDocument.Create();
        source.AddSmartArt(WordSmartArtType.BasicProcess).SetNodeText(0, "Hidden");
        source.AddSmartArt(WordSmartArtType.BasicProcess).SetNodeText(0, "Shown");
        using WordDocument word = OfficeIMO.Tests.WordPackageFixture.Edit(source, package => {
            var drawings = package.MainDocumentPart!.Document!.Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>().ToArray();
            var choice = new DocumentFormat.OpenXml.AlternateContentChoice(drawings[0].CloneNode(true)) { Requires = "unknown" };
            choice.AddNamespaceDeclaration("unknown", "urn:example:unknown");
            drawings[0].Parent!.ReplaceChild(new DocumentFormat.OpenXml.AlternateContent(choice,
                new DocumentFormat.OpenXml.AlternateContentFallback(drawings[1].CloneNode(true))), drawings[0]);
            drawings[1].Ancestors<DocumentFormat.OpenXml.Wordprocessing.Paragraph>().First().Remove();
        });

        using var markdown = word.ToMarkdown();

        Assert.Contains("- Shown", markdown.ToMarkdown());
        Assert.DoesNotContain("Hidden", markdown.ToMarkdown());
    }

    [Fact]
    public void OmittedCommentsAreALossAndARebuiltTableOfContentsIsNot() {
        using var word = WordDocument.Create();
        word.AddTableOfContents();
        WordParagraph body = word.AddParagraph("Body");
        var options = new WordMarkdownExportOptions { LossPolicy = OfficeLossPolicy.Fail };

        using (word.ToMarkdown(options, out var report)) {
            Assert.Equal(OfficeDiagnosticSeverity.Information, Assert.Single(report.Diagnostics, d => d.Location == "TableOfContents").Severity);
        }
        body.AddComment("Reviewer", "R", "Check this");
        Assert.Throws<OfficeConversionException>(() => word.ToMarkdown(options));
        Assert.Throws<OfficeConversionException>(() => word.ExtractMarkdownChunks(markdownOptions: options).ToList());
    }

    [Theory]
    [InlineData(@" TOC \o ""1-3"" \h \z \u ", "", OfficeConversionLossKind.None)]
    [InlineData(@" TOC \o ""1-3"" \h \z \u ", "outline", OfficeConversionLossKind.Approximation)]
    [InlineData(@" TOC \o ""1-3"" ", "outline", OfficeConversionLossKind.None)]
    [InlineData(@" TOC \t ""Heading 1,1,Quote,2"" ", "", OfficeConversionLossKind.None)]
    [InlineData(@" TOC \t ""Heading 1,1,Quote,2"" ", "Quote", OfficeConversionLossKind.Approximation)]
    [InlineData(@" TOC \o ""1-3"" \f ", "", OfficeConversionLossKind.None)]
    [InlineData(@" TOC \o ""1-3"" \f ", "entry field", OfficeConversionLossKind.Approximation)]
    [InlineData(@" TOC \o ""1-3"" \f A ", "entry field", OfficeConversionLossKind.None)]
    public void ATableOfContentsIsALossOnlyWhenItListsMoreThanHeadings(string instruction, string other, OfficeConversionLossKind loss) {
        using var source = WordDocument.Create();
        source.AddTableOfContents();
        source.AddParagraph("Chapter").Style = WordParagraphStyle.Heading1;
        source.AddParagraph("Other").Edit(paragraph => {
            if (other == "outline") paragraph.PrependChild(new DocumentFormat.OpenXml.Wordprocessing.ParagraphProperties(new DocumentFormat.OpenXml.Wordprocessing.OutlineLevel { Val = 0 }));
            if (other == "Quote") paragraph.PrependChild(new DocumentFormat.OpenXml.Wordprocessing.ParagraphProperties(new DocumentFormat.OpenXml.Wordprocessing.ParagraphStyleId { Val = "Quote" }));
            if (other == "entry field") paragraph.AppendChild(new DocumentFormat.OpenXml.Wordprocessing.SimpleField { Instruction = @" TC ""Entry"" " });
        });
        using WordDocument word = OfficeIMO.Tests.WordPackageFixture.Edit(source, package => {
            foreach (var code in package.MainDocumentPart!.Document!.Descendants<DocumentFormat.OpenXml.Wordprocessing.FieldCode>()) code.Text = instruction;
            foreach (var field in package.MainDocumentPart!.Document!.Descendants<DocumentFormat.OpenXml.Wordprocessing.SimpleField>().Where(field => field.Instruction!.Value!.Contains("TOC"))) field.Instruction = instruction;
        });

        using var markdown = word.ToMarkdown(new WordMarkdownExportOptions(), out var report);

        Assert.Equal(loss, Assert.Single(report.Diagnostics, d => d.Location == "TableOfContents").LossKind);
    }

    [Fact]
    public void ATableInsideATableCellKeepsItsTextAndIsReported() {
        using var word = WordDocument.Create();
        WordTable outer = word.AddTable(2, 1);
        outer.Rows[1].Cells[0].AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0].Text = "Inner words";
        OfficeConversionReport? report = null;

        string markdown = word.ToMarkdown(new WordMarkdownExportOptions { OnReport = value => report = value }).ToMarkdown();

        Assert.Contains("Inner words", markdown, StringComparison.Ordinal);
        Assert.Single(report!.Diagnostics, item => item.Message.Contains("table inside a Word table cell", StringComparison.Ordinal));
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
