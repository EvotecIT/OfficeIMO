using OfficeIMO.Drawing;
using OfficeIMO.Reporting.Html;
using OfficeIMO.TestAssets;

namespace OfficeIMO.Reporting.Tests;

public sealed class ReportFixedDrawingTests {
    private static ReportResult Prepare(params OfficeDrawing[] drawings) {
        var font = new OfficeFontFaceCollection().Add("Report Test",
            ManagedTextShapingTestAssets.CreateFont(Enumerable.Range(32, 95).ToArray())).Faces.Single();
        return ReportResult.FromFixedPages(drawings, font, default);
    }

    [Fact]
    public void InvalidClippedTextOnSecondPageLeavesHtmlDestinationUntouched() {
        var text = new OfficeDrawing(30, 20).AddText("A\u0001B", 0, 0, 30, 20);
        var page = new OfficeDrawing(30, 20).AddClippedDrawing(text, 0, 0, OfficeClipPath.Rectangle(30, 20));
        var result = Prepare(new OfficeDrawing(30, 20), page);
        using var output = new MemoryStream();
        output.WriteByte(42);
        var error = Assert.Throws<ReportException>(() => result.SaveAsFixedHtml(output));
        Assert.Equal("REPORT_FIXED_HTML_TEXT", error.Code);
        Assert.Equal("Page 2", error.Location);
        Assert.Equal(new byte[] { 42 }, output.ToArray());
    }

    [Fact]
    public void FixedPagesShareOneRasterAndEncodedByteBudget() {
        var page = new OfficeDrawing(72, 72);
        var result = Prepare(page, page);
        var options = new OfficeImageExportOptions { Format = OfficeImageExportFormat.Png };
        var first = ReportFixedDrawing.RenderPages(result.Pages, options, default)[0];
        options.MaxTotalRasterPixels = first.Width * first.Height;
        var pixels = Assert.Throws<OfficeImageExportBatchLimitException>(() =>
            ReportFixedDrawing.RenderPages(result.Pages, options, default));
        Assert.Equal(nameof(options.MaxTotalRasterPixels), pixels.LimitName);
        options.MaxTotalRasterPixels *= 2;
        options.MaxOutputBytes = first.Bytes.Length;
        var bytes = Assert.Throws<OfficeImageExportBatchLimitException>(() =>
            ReportFixedDrawing.RenderPages(result.Pages, options, default));
        Assert.Equal(nameof(options.MaxOutputBytes), bytes.LimitName);
    }
}
