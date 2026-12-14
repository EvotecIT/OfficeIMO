using OfficeIMO.AsciiDoc;
using OfficeIMO.Csv;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Latex;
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
    [Fact]
    public async Task OnlyCallsThatReturnTheValueAloneDeliverTheReport() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("Nothing here is lost");
        var reports = new List<OfficeConversionReport>();
        var pdf = new WordPdfExportOptions { OnReport = reports.Add };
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
        word.AddParagraph("Page");
        using ExcelDocument book = ExcelDocument.Create();
        book.AddSheet("Data").Cell(1, 1).Value(1);
        OpmlDocument outline = OpmlDocument.Parse("<opml version=\"2.0\"><head/><body><outline text=\"A\"/></body></opml>");
        MarkdownDocument markdown = MarkdownDocument.Create().H1("Title");
        var calls = new Action[] {
            () => AsciiDocDocument.Parse("= Title").Document.ToAsciiDoc(new AsciiDocSaveOptions { OnReport = reports.Add }),
            () => AsciiDocDocument.Parse("= Title").Document.ToBytes(new AsciiDocSaveOptions { OnReport = reports.Add }),
            () => LatexDocument.Parse("Text").Document.ToLatex(new LatexSaveOptions { OnReport = reports.Add }),
            () => LatexDocument.Parse("Text").Document.ToBytes(new LatexSaveOptions { OnReport = reports.Add }),
            () => outline.ToOpml(new OpmlSaveOptions { OnReport = reports.Add }),
            () => CsvDocument.Parse("A\n1").ToString(new CsvSaveOptions { OnReport = reports.Add }),
            () => YamlDocument.Parse("a: 1").ToString(new YamlSaveOptions { OnReport = reports.Add }),
            () => markdown.ToMarkdown(new MarkdownSaveOptions { OnReport = reports.Add }),
            () => markdown.ToBytes(new MarkdownSaveOptions { OnReport = reports.Add }),
            () => markdown.ToHtmlParts(new MarkdownHtmlExportOptions { OnReport = reports.Add }),
            () => new OfficeDrawing(10, 10).ToRasterImage(new OfficeImageExportOptions { OnReport = reports.Add }),
            () => new OfficeDrawing(10, 10).ToImage(new OfficeImageExportOptions { OnReport = reports.Add }),
            () => book.ToImages(new ExcelImageExportOptions { OnReport = reports.Add }),
            () => book.Sheets[0].ToImageAsync(new ExcelImageExportOptions { OnReport = reports.Add }).GetAwaiter().GetResult(),
            () => word.ToImages(_ => { }, new WordImageExportOptions { OnReport = reports.Add }),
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
                PersistenceMode = DocumentPersistenceMode.SaveOnDispose, OnReport = _ => throw new FormatException("Rejected by the caller")
            }));
            Assert.Equal(before, File.ReadAllBytes(path));
            using FileStream released = File.Open(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
        } finally {
            File.Delete(path);
        }
    }
}
