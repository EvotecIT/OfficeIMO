using OfficeIMO.AsciiDoc;
using OfficeIMO.Csv;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Jupyter;
using OfficeIMO.Latex;
using OfficeIMO.OpenDocument;
using OfficeIMO.Markdown;
using OfficeIMO.Opml;
using OfficeIMO.Pdf;
using OfficeIMO.Rtf;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using OfficeIMO.Word.Pdf;
using OfficeIMO.Word.Rtf;
using OfficeIMO.Yaml;

namespace OfficeIMO.Tests;

/// <summary>When a conversion hands its report to <see cref="OfficeOutputOptions.OnReport"/>.</summary>
public sealed class OfficeReportDeliveryTests {
    // An export reports a loss when a font is not installed, so the documents name one that the tests supply.
    private const string FontFamily = "OfficeIMO Baseline Sans";
    private static readonly byte[] FontData = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", "OfficeIMOBaselineSans-Regular.ttf"));

    [Fact]
    public void TextParsingPassesTheInputWarningAndItsLocationToTheCaller() {
        var reports = new List<OfficeConversionReport>();
        var options = new YamlLoadOptions { DuplicateKeys = YamlDuplicateKeyPolicy.LastWins, OnReport = reports.Add };
        var document = YamlDocument.Parse("a: 1\na: 2\n", options);
        Assert.Equal("2", document.Root!.AsMapping()["a"].AsString());
        var warning = Assert.Single(Assert.Single(reports).Diagnostics);
        Assert.Equal(OfficeDiagnosticCodes.YamlDuplicateKey, warning.Code);
        Assert.Equal("2:1", warning.Location);
    }

    [Fact]
    public async Task SeekablePdfReportsOnceAndLeavesTheCallerStreamOpenOnCallbackFailure() {
        using var pdf = PdfDocument.Create(builder => builder.Content(content => content.Paragraph("Text")));
        using var stream = new MemoryStream(pdf.ToBytes());
        var reports = new List<OfficeConversionReport>();
        var options = new PdfLoadOptions { InputMode = PdfInputMode.Seekable, OnReport = reports.Add };
        using (await PdfDocument.LoadAsync(stream, options)) {
            Assert.False(Assert.Single(reports).HasLoss);
        }

        stream.Position = 0;
        var error = new InvalidDataException("Rejected by the caller");
        options.OnReport = _ => throw error;
        Assert.Same(error, Assert.Throws<InvalidDataException>(() => PdfDocument.Load(stream, options)));
        Assert.True(stream.CanRead);
    }

    [Fact]
    public async Task TypedOpenDocumentReportsOnlyAfterCheckingTheDocumentKind() {
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".odt");
        try {
            using var source = OdtDocument.Create();
            source.AddParagraph("Text");
            source.Save(path);
            var reports = new List<OfficeConversionReport>();
            var options = new OdfLoadOptions { OnReport = reports.Add };
            await Assert.ThrowsAsync<OfficeInvalidFileException>(() => OdsDocument.LoadAsync(path, options));
            Assert.Empty(reports);
            using var document = await OdtDocument.LoadAsync(path, options);
            Assert.Equal("Text", document.Paragraphs[0].Text);
            Assert.False(Assert.Single(reports).HasLoss);
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public async Task CancelledNotebookReadsDoNotReportCompletion() {
        using var source = JupyterDocument.Create();
        using var stream = new MemoryStream(source.ToBytes());
        var reports = new List<OfficeConversionReport>();
        var options = new JupyterLoadOptions { OnReport = reports.Add };
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => JupyterDocument.LoadAsync(stream, options, new CancellationToken(true)));
        Assert.Empty(reports);
        stream.Position = 0;
        using var notebook = await JupyterDocument.LoadAsync(stream, options);
        Assert.Equal(notebook.Diagnostics.Select(d => d.Code), Assert.Single(reports).Diagnostics.Select(d => d.Code));
    }

    [Fact]
    public async Task OnlyCallsThatReturnTheValueAloneDeliverTheReport() {
        using WordDocument document = WordDocument.Create();
        document.Settings.FontFamily = FontFamily;
        document.AddParagraph("Nothing here is lost");
        var reports = new List<OfficeConversionReport>();
        var pdf = new WordPdfExportOptions { OnReport = reports.Add, PdfOptions = new PdfCreateOptions().FontFamily(FontFamily, FontData) };
        var word = new WordSaveOptions { OnReport = reports.Add };

        using (document.ToPdf(pdf)) { }
        Assert.False(Assert.Single(reports).HasLoss);
        document.ToBytes(word);
        Assert.Equal(2, reports.Count);

        using var output = new MemoryStream();
        document.SaveAsPdf(output, pdf);
        await document.SaveAsPdfAsync(new MemoryStream(), pdf);
        OfficeConversionResult<PdfDocument> result = await document.ToPdfAsync(pdf);
        result.Value.Dispose();
        document.Save(new MemoryStream(), word);
        Assert.Equal(2, reports.Count);
    }

    [Fact]
    public void TextFormsAndInsertedContentDeliverOneReportPerCall() {
        var reports = new List<OfficeConversionReport>();
        using WordDocument word = WordDocument.Create();
        word.Settings.FontFamily = FontFamily;
        word.AddParagraph("Page");
        using ExcelDocument book = ExcelDocument.Create();
        book.AddSheet("Data").Cell(1, 1).Value(1).FontFamily(FontFamily);
        OpmlDocument outline = OpmlDocument.Parse("<opml version=\"2.0\"><head/><body><outline text=\"A\"/></body></opml>");
        MarkdownDocument markdown = MarkdownDocument.Create();
        markdown.AddHeading("Title", 1);
        var excelImages = new ExcelImageExportOptions { OnReport = reports.Add };
        excelImages.Fonts.Add(FontFamily, FontData);
        var wordImages = new WordImageExportOptions { OnReport = reports.Add };
        wordImages.Fonts.Add(FontFamily, FontData);
        var calls = new Action[] {
            () => AsciiDocDocument.Parse("= Title").ToAsciiDoc(new AsciiDocSaveOptions { OnReport = reports.Add }),
            () => AsciiDocDocument.Parse("= Title").ToBytes(new AsciiDocSaveOptions { OnReport = reports.Add }),
            () => LatexDocument.Parse("Text").ToLatex(new LatexSaveOptions { OnReport = reports.Add }),
            () => LatexDocument.Parse("Text").ToBytes(new LatexSaveOptions { OnReport = reports.Add }),
            () => outline.ToOpml(new OpmlSaveOptions { OnReport = reports.Add }),
            () => CsvDocument.Parse("A\n1").ToCsv(new CsvSaveOptions { OnReport = reports.Add }),
            () => YamlDocument.Parse("a: 1").ToYaml(new YamlSaveOptions { OnReport = reports.Add }),
            () => markdown.ToMarkdown(new MarkdownSaveOptions { OnReport = reports.Add }),
            () => markdown.ToBytes(new MarkdownSaveOptions { OnReport = reports.Add }),
            () => markdown.ToHtmlParts(new MarkdownHtmlExportOptions { OnReport = reports.Add }),
            () => new OfficeDrawing(10, 10).ToRasterImage(new OfficeImageExportOptions { OnReport = reports.Add }),
            () => new OfficeDrawing(10, 10).ToImage(new OfficeImageExportOptions { OnReport = reports.Add }),
            () => book.ToImages(excelImages),
            () => word.ToImages(wordImages),
            () => word.AddHtml("<p>Added</p>", new HtmlWordExportOptions { OnReport = reports.Add }),
            () => word.ExportFlatOpc(new WordSaveOptions { OnReport = reports.Add }),
            () => { foreach (var _ in OfficeIMO.Word.Markdown.WordMarkdownExtractionExtensions.ExtractMarkdownChunks(word, new() { OnReport = reports.Add })) { } },
            () => {
                using var writer = ExcelDocument.CreateWriter(new MemoryStream(), new ExcelWriterOptions { OnReport = reports.Add });
                writer.WriteTable("Data", new[] { new { Id = 1 } });
            },
            () => {
                using var writer = WordDocument.CreateWriter(new MemoryStream(), new WordWriterOptions { OnReport = reports.Add });
                writer.Complete();
            }
        };

        Assert.All(calls, call => {
            reports.Clear();
            call();
            Assert.False(Assert.Single(reports).HasLoss);
        });
    }

    [Fact]
    public void RefusedConversionDeliversTheReportTheExceptionCarries() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("Chart").AddChart(OfficeChartType.Pie, new OfficeChartData(["A", "B"], [new OfficeSeries("Share", [1D, 2D])]));
        var reports = new List<OfficeConversionReport>();

        OfficeConversionException refused = Assert.ThrowsAny<OfficeConversionException>(() =>
            document.ToRtf(new WordRtfExportOptions { LossPolicy = OfficeLossPolicy.Fail, OnReport = reports.Add }));

        Assert.True(refused.Report.HasLoss);
        Assert.Same(refused.Report, Assert.Single(reports));
    }

    [Fact]
    public void LoadDeliversTheReportAndAFailingCallbackLeavesTheFileAlone() {
        string path = Path.Combine(Path.GetTempPath(), "officeimo-report-" + Guid.NewGuid().ToString("N") + ".xlsx");
        try {
            using (ExcelDocument created = ExcelDocument.Create()) {
                created.AddSheet("Data").Cell(1, 1).Value(1);
                created.Save(path);
            }
            byte[] before = File.ReadAllBytes(path);
            var reports = new List<OfficeConversionReport>();

            using (ExcelDocument loaded = ExcelDocument.Load(path, new ExcelLoadOptions { OnReport = reports.Add })) {
                Assert.Equal("Data", Assert.Single(loaded.Sheets).Name);
            }
            Assert.False(Assert.Single(reports).HasLoss);

            Assert.Throws<FormatException>(() => ExcelDocument.Load(path, new ExcelLoadOptions {
                PersistenceMode = OfficeDocumentPersistenceMode.SaveOnDispose, OnReport = _ => throw new FormatException("Rejected by the caller")
            }));
            Assert.Equal(before, File.ReadAllBytes(path));
            using FileStream released = File.Open(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
        } finally {
            File.Delete(path);
        }
    }
}
