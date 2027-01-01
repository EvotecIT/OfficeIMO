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

    /// <summary>Straightening makes the picture larger than the page, and a quarter-turn doesn't.</summary>
    [Theory]
    [InlineData(93D, false)]
    [InlineData(184D, true)]
    public async Task APageIsStillTurnedWhenItCannotBeStraightened(double turn, bool engineRefuses) {
        OfficeRasterImage scan = OcrScanFixture.Rotate(OcrScanFixture.CreatePage(), turn);
        long pixels = (long)scan.Width * scan.Height;
        var reader = new OcrScanFixture();
        var options = new PdfOcrMergeOptions { DetectOrientation = true };
        if (!engineRefuses) options.MaxPixelsPerPage = pixels;
        var engine = new DelegateOcrEngine("fixture", (request, token) => engineRefuses && (long)request.PixelWidth!.Value * request.PixelHeight!.Value > pixels
            ? throw new InvalidOperationException("The picture is too large.") : reader.Engine.RecognizeAsync(request, token), reader.Engine.Capabilities);

        PdfOcrPageMergeResult page = (await new PdfImageDocumentSource(scan.ToBytes(OfficeImageExportFormat.Png), "scan.png").ReadWithOcrAsync(engine, options)).Pages[0];

        Assert.Equal("Readable", Assert.Single(page.Words).Text);
        Assert.Contains(page.Diagnostics, static message => message.StartsWith("ocr-image-straightened:", StringComparison.Ordinal));
        Assert.Equal(!engineRefuses, page.Diagnostics.Any(static message => message.StartsWith("ocr-scan-limit:", StringComparison.Ordinal)));
    }

    private static PdfDocument CreatePdf(OfficeRasterImage scan) => PdfDocument.Load(PdfDocument.CreateFromImages(new[] {
        new PdfImageDocumentSource(scan.ToBytes(OfficeImageExportFormat.Png, new OfficeRasterEncodingOptions { Png = { DpiX = 200, DpiY = 200 } }), "scan.png")
    }).ToBytes());
}
