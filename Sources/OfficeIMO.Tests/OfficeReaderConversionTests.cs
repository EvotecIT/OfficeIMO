using OfficeIMO.Excel;
using OfficeIMO.Pdf;
using OfficeIMO.Reader;
using OfficeIMO.Reader.All;
using OfficeIMO.Word;

namespace OfficeIMO.Tests;

public sealed class OfficeReaderConversionTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task NormalizedContentUsesTheSameProjectionAndKeepsCallerStreamsOpen(bool asynchronous) {
        using var word = WordDocument.Create();
        word.AddParagraph("Normalized source content");
        using var input = new MemoryStream(word.ToBytes());
        var reader = new OfficeDocumentReaderBuilder().AddAllOfficeIMOHandlers().Build();
        OfficeDocumentReadResult source = reader.ReadDocument(input, "source.docx");
        var options = new ReaderPdfExportOptions { IncludeMetadata = false };
        using PdfDocument model = asynchronous
            ? (await source.ToPdfAsync(options)).Value
            : source.ToPdf(options, out _);
        Assert.Contains("Normalized source content", model.ExtractText());
        using var destination = new MemoryStream();
        OfficeConversionReport report = asynchronous
            ? await source.SaveAsPdfAsync(destination, options)
            : source.SaveAsPdf(destination, options);
        Assert.Equal("Pdf", report.Target);
        Assert.True(report.ItemsWritten > 0);
        Assert.True(destination.CanWrite);
        destination.Position = 0;
        using var loaded = PdfDocument.Load(destination);
        Assert.Contains("Normalized source content", loaded.ExtractText());
        Assert.Contains("Normalized source content", loaded.ExtractMarkdown());
        using var cancelled = new CancellationTokenSource();
        cancelled.Cancel();
        byte[] retained = destination.ToArray();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => source.SaveAsPdfAsync(destination, options, cancelled.Token));
        Assert.Equal(retained, destination.ToArray());
    }

    // U+10FFFF is not a character, so no font draws it.
    [Theory]
    [InlineData("Word")]
    [InlineData("Rtf")]
    [InlineData("PowerPoint")]
    [InlineData("Excel")]
    [InlineData("Markdown")]
    [InlineData("Reader")]
    public void ACharacterNoFontCoversIsReportedInsteadOfRefusingThePdf(string source) {
        const string text = "before \U0010FFFF after";
        OfficeConversionReport report = Save(OfficeLossPolicy.Report, out byte[] pdf);
        using PdfDocument loaded = PdfDocument.Load(new MemoryStream(pdf));
        Assert.Contains("after", loaded.ExtractText());
        Assert.True(report.HasLoss);
        Assert.Throws<OfficeConversionException>(() => Save(OfficeLossPolicy.Fail, out _));

        OfficeConversionReport Save(OfficeLossPolicy policy, out byte[] bytes) {
            using var output = new MemoryStream();
            OfficeConversionReport saved;
            switch (source) {
                case "Word": {
                    using var word = WordDocument.Create();
                    word.AddParagraph(text);
                    saved = OfficeIMO.Word.Pdf.WordPdfConverterExtensions.SaveAsPdf(word, output, new OfficeIMO.Word.Pdf.WordPdfExportOptions { LossPolicy = policy });
                    break;
                }
                case "Rtf": {
                    var rtf = OfficeIMO.Rtf.RtfDocument.Create();
                    rtf.AddParagraph(text);
                    saved = OfficeIMO.Rtf.Pdf.RtfPdfConverterExtensions.SaveAsPdf(rtf, output, new OfficeIMO.Rtf.Pdf.RtfPdfExportOptions { LossPolicy = policy });
                    break;
                }
                case "PowerPoint": {
                    using var deck = OfficeIMO.PowerPoint.PowerPointDocument.Create();
                    deck.AddSlide().AddTextBox(text);
                    saved = OfficeIMO.PowerPoint.Pdf.PowerPointPdfConverterExtensions.SaveAsPdf(deck, output, new OfficeIMO.PowerPoint.Pdf.PowerPointPdfExportOptions { LossPolicy = policy });
                    break;
                }
                case "Excel": {
                    using var book = OfficeIMO.Excel.ExcelDocument.Create();
                    book.AddSheet("Data").Cell(1, 1).Value(text);
                    saved = OfficeIMO.Excel.Pdf.ExcelPdfConverterExtensions.SaveAsPdf(book, output, new OfficeIMO.Excel.Pdf.ExcelPdfExportOptions { LossPolicy = policy });
                    break;
                }
                case "Markdown":
                    saved = OfficeIMO.Markdown.Pdf.MarkdownPdfConverterExtensions.SaveAsPdf(OfficeIMO.Markdown.MarkdownDocument.Parse(text), output,
                        new OfficeIMO.Markdown.Pdf.MarkdownPdfExportOptions { LossPolicy = policy });
                    break;
                default: {
                    using var input = new MemoryStream(System.Text.Encoding.UTF8.GetBytes(text));
                    var reader = new OfficeDocumentReaderBuilder().AddAllOfficeIMOHandlers().Build();
                    saved = reader.ReadDocument(input, "source.txt").SaveAsPdf(output, new ReaderPdfExportOptions { LossPolicy = policy });
                    break;
                }
            }
            bytes = output.ToArray();
            return saved;
        }
    }
}
