using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed partial class PdfAuthoringLayoutDiagnosticsTests {
    private const double Size = 36D;

    // An italic "f" paints beyond its advance. The cell clip sits at the advance, a fraction of a point inside the
    // ink, or clear of the ink; only the last keeps all of it.
    [Theory]
    [InlineData("advance", true)]
    [InlineData("fraction", true)]
    [InlineData("clear", false)]
    public void EmbeddedGlyphInkBeyondTheCellClipIsReported(string edge, bool clipped) {
        byte[] font = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Typography", "Carlito-Italic.ttf"));
        OfficeTrueTypeFont program = Assert.IsType<OfficeTrueTypeFont>(OfficeTrueTypeFont.LoadOrNull(font));
        double advance = program.Measure("f", Size);
        double inkRight = program.GetTextContours("f", 0D, 0D, Size).SelectMany(contour => contour).Max(point => point.X);
        Assert.True(inkRight > advance + 0.5D, $"The glyph must overhang its advance ({advance} against {inkRight}) for this case to mean anything.");
        double width = edge switch {
            "advance" => advance + 0.01D,
            "fraction" => inkRight - 0.1D,
            _ => inkRight + 0.5D
        };

        var report = new PdfConversionReport();
        PdfCreateOptions options = CreateOptions(report).EmbedStandardFont(PdfStandardFont.Helvetica, font, "Italic overhang probe");
        PdfTableStyle style = CreateTableStyle(null);
        style.ClipTextToCellBounds = true;
        style.BorderColor = null;
        style.FontSize = global::OfficeIMO.OfficeLength.Points(Size);
        style.ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(width) };
        // Plain repeated text shares one layout across the rows; every occurrence still reports its own loss.
        var cell = new PdfTableCell("f").WithNoWrap();
        PdfDocument.Create(options).Table(new[] { new[] { cell }, new[] { cell }, new[] { cell } }, style: style)
            .ToBytes(options: new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });

        Assert.Equal(clipped ? 3 : 0, report.Warnings.Count(warning => warning.Code == "table-cell-paint-clipped"));
        Assert.Equal(clipped, report.HasLoss);
    }
}
