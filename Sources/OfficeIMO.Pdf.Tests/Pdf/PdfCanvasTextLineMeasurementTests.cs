using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfCanvasTextLineMeasurementTests {
    [Fact]
    public void MeasureLineComposesTheRunTheTextBoxDraws() {
        var options = new PdfCreateOptions { EmbedDefaultFonts = false };
        var boldBox = new PdfCanvasTextBoxStyle { Font = PdfStandardFont.HelveticaBold, FontSize = OfficeLength.Points(10) };

        // The box font fills a run without one; an explicit run font is kept.
        var defaulted = boldBox.MeasureLine(new PdfTextRun("iiii"), options)!;
        var bold = boldBox.MeasureLine(new PdfTextRun("iiii", standardFont: PdfStandardFont.HelveticaBold), options)!;
        var regular = boldBox.MeasureLine(new PdfTextRun("iiii", standardFont: PdfStandardFont.Helvetica), options)!;
        Assert.Equal(bold.Advance, defaulted.Advance, 6);
        Assert.True(regular.Advance < defaulted.Advance);

        // A tab is layout spacing, not a glyph to encode; an unsupported visible glyph still is.
        var plainBox = new PdfCanvasTextBoxStyle { FontSize = OfficeLength.Points(10) };
        var tabbed = plainBox.MeasureLine(new PdfTextRun("A\tB"), options, measurePaint: true)!;
        Assert.True(tabbed.CanEncode);
        Assert.NotNull(tabbed.PaintWidth);
        Assert.False(plainBox.MeasureLine(new PdfTextRun("A\tĀ"), options, measurePaint: true)!.CanEncode);
    }
}
