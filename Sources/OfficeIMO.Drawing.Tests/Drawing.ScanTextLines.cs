using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public class DrawingScanTextLineTests {
    [Theory]
    [InlineData(0D, 0D, false)]
    [InlineData(3D, 3D, false)]
    [InlineData(-12D, -12D, false)]
    [InlineData(180D, 0D, false)]
    // Lines from top to bottom lean from the other axis.
    [InlineData(90D, 0D, true)]
    [InlineData(272D, 2D, true)]
    public void TheLeanOfTextIsFoundBesideADarkScannerBedAndRules(double turn, double lean, bool sideways) {
        OfficeRasterImage page = Rotate(CreatePage(ruled: true), turn);
        // The bed stays level, however the page lies on it.
        page.FillRectangle(0, 0, page.Width, 30, OfficeColor.Black);
        page.FillRectangle(0, 0, 30, page.Height, OfficeColor.Black);

        OfficeScanProcessor.TextLineEstimate lines = Estimate(page);

        Assert.InRange(lines.Degrees, lean - 0.15D, lean + 0.15D);
        Assert.True(lines.Confidence >= new OfficeScanProcessingOptions().MinimumDeskewConfidence);
        Assert.Equal(sideways, lines.SidewaysConfidence > 0.1D);
    }

    [Fact]
    public void AScatterOfShapesHasNoLean() {
        var picture = new OfficeRasterImage(700, 700, OfficeColor.White);
        var random = new Random(7);
        for (int i = 0; i < 400; i++) picture.FillRectangle(random.Next(20, 670), random.Next(20, 670), random.Next(4, 12), random.Next(4, 12), OfficeColor.Black);

        Assert.True(Estimate(picture).Confidence < new OfficeScanProcessingOptions().MinimumDeskewConfidence);
    }

    [Fact]
    public void TheLeanOfFaintTextIsFoundAndCorrected() {
        OfficeRasterImage page = Rotate(CreatePage(ruled: false, OfficeColor.FromRgb(235, 235, 235)), 3D);

        OfficeScanProcessingReport report = OfficeScanProcessor.Process(page, new OfficeScanProcessingOptions { NormalizeBackground = false }).Report;

        Assert.InRange(report.AppliedDeskewDegrees, -3.15D, -2.85D);
    }

    [Fact]
    public void GrainyPaperWithoutTextHasNoLean() {
        var paper = new OfficeRasterImage(700, 900, OfficeColor.FromRgb(240, 240, 240));
        var random = new Random(5);
        for (int i = 0; i < 900; i++) {
            byte shade = (byte)random.Next(220, 240);
            paper.FillRectangle(random.Next(0, 690), random.Next(0, 890), random.Next(2, 9), random.Next(2, 9), OfficeColor.FromRgb(shade, shade, shade));
        }

        Assert.True(Estimate(paper).Confidence < new OfficeScanProcessingOptions().MinimumDeskewConfidence);
    }

    [Fact]
    public void TheMemoryLimitCoversTheShapesThatTheAnalysisKeeps() {
        var source = new OfficeRasterImage(1200, 1200, OfficeColor.White);
        var options = new OfficeScanProcessingOptions { NormalizeBackground = false, MaxWorkingBytes = 24_000_000L };

        Assert.Throws<OfficeLimitExceededException>(() => OfficeScanProcessor.Process(source, options));
        options.Deskew = false;
        Assert.InRange(OfficeScanProcessor.Process(source, options).Report.EstimatedPeakWorkingBytes, 1L, options.MaxWorkingBytes);
    }

    /// <summary>White corners beside darker paper look like the only paper to text recognition.</summary>
    [Fact]
    public void TheCornersThatARotationUncoversContinueThePaper() {
        OfficeColor paper = OfficeColor.FromRgb(180, 160, 120);
        var source = new OfficeRasterImage(200, 100, paper);

        OfficeRasterImage turned = OfficeScanProcessor.Process(source, new OfficeScanProcessingOptions {
            StraightenDegrees = 10, Deskew = false, NormalizeBackground = false, ColorMode = OfficeScanColorMode.PreserveColor
        }).Image;

        Assert.Equal(paper, turned.GetPixel(0, 0));
        Assert.Equal(paper, turned.GetPixel(turned.Width - 1, turned.Height - 1));
    }

    private static OfficeScanProcessor.TextLineEstimate Estimate(OfficeRasterImage image) =>
        OfficeScanProcessor.EstimateTextLines(image, new OfficeScanProcessingOptions(), CancellationToken.None);

    private static OfficeRasterImage CreatePage(bool ruled, OfficeColor? ink = null) {
        var page = new OfficeRasterImage(700, 900, OfficeColor.White);
        var random = new Random(3);
        for (int y = 120; y < 780; y += 26) {
            int end = random.Next(400, 600);
            for (int x = 110; x < end; x += random.Next(9, 16)) {
                int height = random.Next(3) == 0 ? 12 : 8;
                page.FillRectangle(x, y - height, 6, height, ink ?? OfficeColor.Black);
            }
        }
        if (ruled) for (int x = 100; x <= 620; x += 260) page.FillRectangle(x, 100, 2, 700, OfficeColor.Black);
        return page;
    }

    private static OfficeRasterImage Rotate(OfficeRasterImage page, double degrees) {
        OfficeTransform rotation = OfficeTransform.RotateDegrees(degrees);
        var bounds = rotation.TransformRectangleBounds(0D, 0D, page.Width, page.Height);
        return OfficeRasterResampler.Transform(page, rotation.Then(OfficeTransform.Translate(-bounds.Left, -bounds.Top)),
            (int)Math.Ceiling(bounds.Right - bounds.Left), (int)Math.Ceiling(bounds.Bottom - bounds.Top), OfficeColor.White);
    }
}
