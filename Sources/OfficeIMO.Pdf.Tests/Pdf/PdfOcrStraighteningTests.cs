using OfficeIMO.Drawing;
using OfficeIMO.Ocr;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.Ocr;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

/// <summary>Scanned pages that lean or lie on their side are straightened for the engine, and their words stay on the page as it is.</summary>
public sealed class PdfOcrStraighteningTests {
    [Theory]
    [InlineData(5D, 1, false)]
    [InlineData(90D, 2, false)]
    [InlineData(176D, 3, false)]
    // Asking for the orientation of every page costs one call for each, and no other for a turned one.
    [InlineData(180D, 2, true)]
    public async Task WordsOfAStraightenedPageStayInPlace(double turn, int calls, bool detectOrientation) {
        OfficeRasterImage scan = OcrScanFixture.Rotate(OcrScanFixture.CreatePage(), turn);
        var reader = new OcrScanFixture();

        PdfOcrMergeResult result = await CreatePdf(scan).ReadWithOcrAsync(reader.Engine, new PdfOcrMergeOptions { DetectOrientation = detectOrientation });

        Assert.Equal(calls, reader.Requests.Count);
        PdfOcrPageMergeResult page = result.Pages[0];
        PdfRecognizedWord word = Assert.Single(page.Words);
        Assert.Equal("Readable", word.Text);
        double pointsPerPixel = result.Document.Pages[0].Width / scan.Width;
        (double x, double y) = OcrScanFixture.FindMark(scan);
        Assert.InRange((word.X + word.Width / 2D) / pointsPerPixel, x - 2D, x + 2D);
        Assert.InRange((word.Y + word.Height / 2D) / pointsPerPixel, y - 2D, y + 2D);
        Assert.NotNull(page.ScanProcessing);
        Assert.Contains(page.Diagnostics, static message => message.StartsWith("ocr-image-straightened:", StringComparison.Ordinal));
    }

    [Theory]
    [InlineData(0D, true)]
    [InlineData(5D, false)]
    public async Task AStraightPageOrACallerWithoutStraighteningSendsThePageAsItIs(double turn, bool straighten) {
        OfficeRasterImage scan = OcrScanFixture.Rotate(OcrScanFixture.CreatePage(), turn);
        var reader = new OcrScanFixture { ReadsEverything = true };

        PdfOcrMergeResult result = await CreatePdf(scan).ReadWithOcrAsync(reader.Engine, new PdfOcrMergeOptions { StraightenScans = straighten });

        Assert.Single(reader.Requests);
        Assert.Null(result.Pages[0].ScanProcessing);
    }

    private static PdfDocument CreatePdf(OfficeRasterImage scan) => PdfDocument.Load(PdfDocument.CreateFromImages(new[] {
        new PdfImageDocumentSource(scan.ToBytes(OfficeImageExportFormat.Png, new OfficeRasterEncodingOptions { Png = { DpiX = 200, DpiY = 200 } }), "scan.png")
    }).ToBytes());
}
