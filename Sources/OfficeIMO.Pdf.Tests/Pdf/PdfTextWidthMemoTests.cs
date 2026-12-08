using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfTextWidthMemoTests {
    [Fact]
    public void ReplacingAnEmbeddedFontMeasuresWithTheNewFont() {
        byte[] narrow = TrackedFont(0);
        byte[] wide = TrackedFont(400);
        var style = new PdfCanvasTextBoxStyle();
        var run = new PdfTextRun("AABB", fontSize: OfficeLength.Points(12D));

        var options = new PdfCreateOptions { DefaultFontSize = OfficeLength.Points(12D) };
        options.EmbedStandardFont(PdfStandardFont.Helvetica, narrow, "Measured");
        double before = style.MeasureLine(run, options)!.Advance;
        options.EmbedStandardFont(PdfStandardFont.Helvetica, wide, "Measured");
        double replaced = style.MeasureLine(run, options)!.Advance;

        var fresh = new PdfCreateOptions { DefaultFontSize = OfficeLength.Points(12D) };
        fresh.EmbedStandardFont(PdfStandardFont.Helvetica, wide, "Measured");
        double expected = style.MeasureLine(run, fresh)!.Advance;

        Assert.NotEqual(before, expected, 3);
        Assert.Equal(expected, replaced, 6);
    }

    private static byte[] TrackedFont(short tracking) {
        string? path = PdfComplianceTestFonts.FindBundledTrueTypeFont();
        Assert.NotNull(path);
        return ManagedTextShapingTestAssets.AddTrackingTable(File.ReadAllBytes(path!),
            ManagedTextShapingTestAssets.CreateTrackingTable(new[] { 10D, 20D }, new[] { 0D },
                new[] { new[] { tracking, tracking } }));
    }
}
