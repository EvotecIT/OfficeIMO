using System.Text;
using OfficeIMO.Markdown;
using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint;
using OfficeIMO.Rtf;
using OfficeIMO.Rtf.Pdf;
using OfficeIMO.Word.Html;

namespace OfficeIMO.Workflows.Tests;

public sealed class ConversionNativeOptionsTests {
    [Fact]
    public async Task RegisteredRtfPdfUsesAnExplicitTheme() {
        OfficeTheme theme = OfficeTheme.Modern.WithTypeScale(OfficeTheme.Modern.TypeScale.With(body: OfficeLength.Points(21)));
        using var input = new MemoryStream(Encoding.ASCII.GetBytes(@"{\rtf1\ansi\fs18 Registered marker}"));
        using var output = new MemoryStream();
        await OfficeConverter.ConvertAsync(input, OfficeDocumentFormat.Rtf, output, OfficeDocumentFormat.Pdf,
            new OfficeConversionOptions {
                Theme = theme,
                RouteOptions = new OfficeWorkflowRouteOptions {
                    Rtf = new RtfPdfExportOptions { PdfOptions = { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic(), TextFallbacks = PdfTextFallbackFeatures.None } }
                }
            });
        using var pdf = PdfDocument.Load(new MemoryStream(output.ToArray()));
        Assert.Equal(21D, Assert.Single(pdf.Read().TextBlocks,
            block => block.Text.Contains("Registered marker", StringComparison.Ordinal)).FontSize, 2);
        Assert.True(input.CanRead);
        Assert.True(output.CanWrite);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task PdfMarkdownUsesNativeContentPasswordAndProjectionSettings(bool encrypted) {
        OfficeWorkflow.RegisterConversions();
        using var document = PdfDocument.Create(new PdfCreateOptions {
            Encryption = encrypted ? new PdfStandardEncryptionOptions("reader") { OwnerPassword = "owner" } : null
        });
        document.Compose(builder => {
            builder.Page(page => page.Content(content => content.Paragraph("First Markdown content marker")));
            builder.Page(page => page.Content(content => content.Paragraph("Second Markdown content marker")));
        });
        var native = new PdfLogicalMarkdownOptions { IncludePageSeparators = false };
        using var input = new MemoryStream(document.ToBytes());
        using var output = new MemoryStream();
        OfficeConversionReport report = await OfficeConverter.ConvertAsync(input, OfficeDocumentFormat.Pdf,
            output, OfficeDocumentFormat.Markdown, new OfficeConversionOptions {
                PdfLoad = new PdfLoadOptions { Password = encrypted ? "reader" : null },
                RouteOptions = new OfficeWorkflowRouteOptions { PdfMarkdown = native }
            });
        string markdown = Encoding.UTF8.GetString(output.ToArray());
        Assert.Contains("First Markdown content marker", markdown);
        Assert.Contains("Second Markdown content marker", markdown);
        Assert.DoesNotContain("---", markdown);
        Assert.Contains(report.Diagnostics, finding => finding.Code == "PDF_MARKDOWN_LOGICAL_PROJECTION"
            && finding.LossKind == OfficeConversionLossKind.Approximation);
        Assert.True(input.CanRead);
        Assert.True(output.CanWrite);
        Assert.False(native.IncludePageSeparators);
    }

    [Fact]
    public async Task PdfMarkdownStrictLossWritesNoExternalOutput() {
        OfficeWorkflow.RegisterConversions();
        using var document = PdfDocument.Create(builder => builder.Content(content => content.Paragraph("Strict Markdown marker")));
        using var input = new MemoryStream(document.ToBytes());
        using var output = new MemoryStream();
        OfficeConversionException error = await Assert.ThrowsAsync<OfficeConversionException>(() =>
            OfficeConverter.ConvertAsync(input, OfficeDocumentFormat.Pdf, output, OfficeDocumentFormat.Markdown,
                new OfficeConversionOptions { LossPolicy = OfficeLossPolicy.Fail }));
        Assert.True(error.Report.HasLoss);
        Assert.Contains(error.Report.Diagnostics, finding => finding.Code == "PDF_MARKDOWN_LOGICAL_PROJECTION");
        Assert.Equal(0, output.Length);
    }

    [Fact]
    public async Task CanonicalMarkdownHtmlUsesReaderLimitsBeforeWriting() {
        using var input = new MemoryStream(Encoding.UTF8.GetBytes("Long source marker"));
        using var output = new MemoryStream();
        OfficeIMO.OfficeLimitExceededException error = await Assert.ThrowsAsync<OfficeIMO.OfficeLimitExceededException>(() => OfficeConverter.ConvertAsync(input, OfficeDocumentFormat.Markdown,
            output, OfficeDocumentFormat.Html, new OfficeConversionOptions { MarkdownHtml = new MarkdownHtmlExportOptions {
                ReaderOptions = new MarkdownLoadOptions { MaxInputCharacters = 4 }
            } }));
        Assert.Equal("MaxInputCharacters", error.LimitName);
        Assert.Equal(0, output.Length);
        Assert.True(input.CanRead);
    }

    [Fact]
    public async Task HtmlRtfImportRetainsWordCssFontAndBaseDirectoryBehavior() {
        string directory = Directory.CreateTempSubdirectory("officeimo-html-rtf-import-").FullName;
        try {
            await File.WriteAllTextAsync(Path.Combine(directory, "style.css"), "p { color: #123456; }");
            var import = new HtmlWordExportOptions { BasePath = directory, FontFamily = "Courier New" };
            import.StylesheetPaths.Add("style.css");
            import.StylesheetContents.Add("p { font-size: 17pt; }");
            using var input = new MemoryStream(Encoding.UTF8.GetBytes("<p>Import marker</p>"));
            using var output = new MemoryStream();
            OfficeConversionReport report = await OfficeConverter.ConvertAsync(input, OfficeDocumentFormat.Html, output,
                OfficeDocumentFormat.Rtf, new OfficeConversionOptions { RouteOptions = new OfficeWorkflowRouteOptions { HtmlRtfImport = import } });
            output.Position = 0;
            using RtfDocument document = RtfDocument.Load(output);
            Assert.Contains(document.Fonts, font => font.Name == "Courier New");
            Assert.Contains(document.Colors, color => color.Red == 0x12 && color.Green == 0x34 && color.Blue == 0x56);
            Assert.Contains(document.Paragraphs.SelectMany(paragraph => paragraph.Runs), run => run.FontSize == OfficeLength.Points(17));
            Assert.Contains(document.Paragraphs, paragraph => paragraph.ToPlainText().Contains("Import marker", StringComparison.Ordinal));
            Assert.Equal("Html", report.Source, ignoreCase: true);
        } finally { Directory.Delete(directory, recursive: true); }
    }

    [Theory]
    [InlineData(MarkdownSlideBreak.ThematicBreakOrHeading, 3)]
    [InlineData(MarkdownSlideBreak.ThematicBreak, 2)]
    [InlineData(MarkdownSlideBreak.Heading, 3)]
    public async Task MarkdownDeckOptionsControlRealSlideBoundariesFrontMatterAndNotes(MarkdownSlideBreak split, int slides) {
        using var source = new MemoryStream(Encoding.UTF8.GetBytes("---\ntitle: Cover marker\nsubtitle: Subtitle marker\nauthor: Author marker\n---\n\n# First\n\nBody marker\n\n> Private speaker marker\n\n---\n\n# Second\n\n- List marker\n"));
        using var output = new MemoryStream();
        await OfficeConverter.ConvertAsync(source, OfficeDocumentFormat.Markdown, output, OfficeDocumentFormat.PowerPoint,
            new OfficeConversionOptions { RouteOptions = new OfficeWorkflowRouteOptions {
                MarkdownPowerPoint = new MarkdownPowerPointExportOptions { SlideBreak = split,
                    SlideSize = PowerPointSlideSizePreset.Screen4x3 }
            } });
        output.Position = 0;
        using PowerPointDocument presentation = PowerPointDocument.Load(output);
        Assert.Equal(slides, presentation.Slides.Count);
        Assert.Equal(10, presentation.SlideSize.Width.ToInches(), 5);
        string visible = string.Join("\n", presentation.Slides.SelectMany(slide => slide.TextBoxes).Select(box => box.Text));
        Assert.Contains("Cover marker", visible, StringComparison.Ordinal);
        Assert.Contains("Author marker", visible, StringComparison.Ordinal);
        Assert.DoesNotContain("Private speaker marker", visible, StringComparison.Ordinal);
        Assert.Contains(presentation.Slides, slide => slide.Notes.Text.Contains("Private speaker marker", StringComparison.Ordinal));
    }

    [Fact]
    public async Task MarkdownDeckCanKeepQuotesVisibleAndOmitFrontMatterWithAnotherTitleLevel() {
        using MarkdownDocument source = MarkdownDocument.Parse("---\ntitle: Omitted cover\n---\n\n# Body heading\n\n> Visible quote marker\n\n## Slide title marker\n\nContent marker");
        var converted = await source.ToPowerPointAsync(new MarkdownPowerPointExportOptions { IncludeFrontMatter = false,
            BlockquotesAsNotes = false, TitleHeadingLevel = 2, SlideBreak = MarkdownSlideBreak.Heading });
        using PowerPointDocument presentation = converted.Value;
        Assert.Equal(2, presentation.Slides.Count);
        string visible = string.Join("\n", presentation.Slides.SelectMany(slide => slide.TextBoxes).Select(box => box.Text));
        Assert.DoesNotContain("Omitted cover", visible, StringComparison.Ordinal);
        Assert.Contains("Visible quote marker", visible, StringComparison.Ordinal);
        Assert.All(presentation.Slides, slide => Assert.True(string.IsNullOrEmpty(slide.Notes.Text)));
    }

    [Fact]
    public async Task MarkdownDeckAppliesTheOutputLimitAndConflictPolicy() {
        string directory = Directory.CreateTempSubdirectory("officeimo-markdown-deck-").FullName;
        try {
            string path = Path.Combine(directory, "deck.pptx");
            using MarkdownDocument source = MarkdownDocument.Parse("# Title\n\nBody");
            var limited = new MarkdownPowerPointExportOptions { MaxOutputBytes = 1000 };
            using var output = new MemoryStream();
            await Assert.ThrowsAsync<OfficeConversionException>(() => source.SaveAsPowerPointAsync(output, limited));
            await Assert.ThrowsAsync<OfficeConversionException>(() => source.SaveAsPowerPointAsync(path, limited));
            Assert.Equal(0, output.Length);
            Assert.False(File.Exists(path));

            await source.SaveAsPowerPointAsync(path);
            byte[] first = File.ReadAllBytes(path);
            await Assert.ThrowsAsync<OfficeConversionException>(() => source.SaveAsPowerPointAsync(path, new MarkdownPowerPointExportOptions { FileConflict = OfficeFileConflictPolicy.Fail }));
            Assert.Equal(first, File.ReadAllBytes(path));
            OfficeConversionReport renamed = await source.SaveAsPowerPointAsync(path, new MarkdownPowerPointExportOptions { FileConflict = OfficeFileConflictPolicy.Rename });
            Assert.NotEqual(path, renamed.OutputPath);
            Assert.True(File.Exists(renamed.OutputPath));
        } finally { Directory.Delete(directory, recursive: true); }
    }

    [Fact]
    public async Task MarkdownDeckRejectsDisallowedLocalImagesBeforeWriting() {
        string directory = Directory.CreateTempSubdirectory("officeimo-markdown-image-policy-").FullName;
        try {
            string path = Path.Combine(directory, "local.png");
            File.Copy(Path.Combine(AppContext.BaseDirectory, "samples", "provenance-demo.png"), path);
            using MarkdownDocument source = MarkdownDocument.Parse($"![Local marker]({path.Replace('\\', '/')})");
            using var output = new MemoryStream();
            OfficeConversionException error = await Assert.ThrowsAsync<OfficeConversionException>(() => source.SaveAsPowerPointAsync(output,
                new MarkdownPowerPointExportOptions { LossPolicy = OfficeLossPolicy.Fail }));
            Assert.Contains(error.Report.Diagnostics, finding => finding.Code == OfficeDiagnosticCodes.ImageSkippedByPolicy);
            Assert.Equal(0, output.Length);
            Assert.True(File.Exists(path));
        } finally { Directory.Delete(directory, recursive: true); }
    }

}
