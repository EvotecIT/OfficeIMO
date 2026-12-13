using OfficeIMO.Pdf.Word;
using OfficeIMO.Pdf.Excel;
using OfficeIMO.Pdf.PowerPoint;
using OfficeIMO.Reader;
using System.Reflection;
using OfficeIMO.Excel.Pdf;
using OfficeIMO.Html.Pdf;
using OfficeIMO.PowerPoint.Pdf;
using OfficeIMO.Reader.Pdf;
using OfficeIMO.Rtf.Pdf;
using OfficeIMO.Word.Pdf;
using Xunit;

namespace OfficeIMO.Pdf.Tests;

public sealed class PdfBridgeApiContracts {
    [Fact]
    public void OpenedDocumentAdaptersPropagateTheCanonicalSemanticPageLimit() {
        byte[] pdf = PdfDocument.Create()
            .Paragraph(paragraph => paragraph.AddText("First page"))
            .PageBreak()
            .Paragraph(paragraph => paragraph.AddText("Second page"))
            .ToBytes();
        PdfDocument document = PdfDocument.Load(new System.IO.MemoryStream(pdf));
        var readOptions = new PdfLoadOptions {
            Pipeline = new PdfUnderstandingPipelineOptions { MaxPages = 1 }
        };

        Assert.Throws<OfficeLimitExceededException>(() =>
            document.ToWord(new PdfWordExportOptions { ReadOptions = readOptions }));
        Assert.Throws<OfficeLimitExceededException>(() =>
            document.ToExcel(new PdfExcelExportOptions { ReadOptions = readOptions }));
        Assert.Throws<OfficeLimitExceededException>(() =>
            document.ToHtml(new PdfHtmlExportOptions { ReadOptions = readOptions }));
        Assert.Throws<OfficeLimitExceededException>(() =>
            document.ToPowerPoint(new PdfPowerPointExportOptions { ReadOptions = readOptions }));
        using var stream = new MemoryStream(pdf, writable: false);
        OfficeLimitExceededException error = Assert.Throws<OfficeLimitExceededException>(() =>
            PdfReaderAdapter.ReadDocument(stream, pdfOptions: new ReaderPdfOptions { LoadOptions = readOptions }));
        Assert.Equal(nameof(PdfReadLimitKind.Pages), Assert.IsType<OfficeLimitExceededException>(error.InnerException).LimitName);
        Assert.Equal(1, error.Limit); Assert.Equal(2, error.Actual);
    }

    [Fact]
    public void WordImportUsesCanonicalPageSelectionWithinTheConfiguredLimit() {
        byte[] pdf = PdfDocument.Create()
            .Paragraph(paragraph => paragraph.AddText("First page marker"))
            .PageBreak()
            .Paragraph(paragraph => paragraph.AddText("Second page marker"))
            .ToBytes();
        PdfDocument document = PdfDocument.Load(new System.IO.MemoryStream(pdf));
        var options = new PdfWordExportOptions {
            ReadOptions = new PdfLoadOptions {
                PageSelection = PdfPageSelection.From(2),
                Pipeline = new PdfUnderstandingPipelineOptions { MaxPages = 1 }
            }
        };

        using OfficeIMO.Word.WordDocument word = document.ToWord(options);
        string text = string.Join(" ", word.Paragraphs.Select(static paragraph => paragraph.Text));

        Assert.Contains("Second page marker", text, StringComparison.Ordinal);
        Assert.DoesNotContain("First page marker", text, StringComparison.Ordinal);
        PdfLoadOptions cloned = options.Clone().ReadOptions!;
        Assert.NotSame(options.ReadOptions, cloned);
        Assert.Equal(options.ReadOptions.PageSelection, cloned.PageSelection);
        Assert.NotNull(cloned.Pipeline);
        Assert.NotNull(options.ReadOptions.Pipeline);
        Assert.Equal(1, cloned.Pipeline!.MaxPages);
        cloned.Pipeline.MaxPages = 2;
        Assert.Equal(1, options.ReadOptions.Pipeline!.MaxPages);
    }

}
