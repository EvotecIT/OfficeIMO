using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Compares waterfall charts with the PowerPoint export described in Documents/Charts/Waterfall/PROVENANCE.md.</summary>
public sealed class PowerPointWaterfallChartTests {
    private static readonly string Fixture = Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Documents", "Charts", "Waterfall", "waterfall.pptx");

    // Pixels of the 960 x 540 slide with the colours of the PowerPoint export.
    [Theory]
    [InlineData(1, 201, 410, "196B24")] // a total
    [InlineData(1, 301, 360, "156082")] // an increase
    [InlineData(1, 301, 400, "FFFFFF")] // below it
    [InlineData(1, 499, 314, "E97132")] // a decrease
    [InlineData(4, 790, 325, "196B24")] // a total below zero
    [InlineData(4, 442, 388, "E97132")] // a decrease that starts below zero
    [InlineData(7, 538, 443, "196B24")] // a total that differs from the running sum
    [InlineData(8, 201, 440, "7030A0")] // the fill of the series
    [InlineData(8, 301, 360, "00B050")] // the fill of one column
    [InlineData(10, 251, 363, "C00000")] // a connector line in the colour of the series
    [InlineData(5, 450, 273, "FFFFFF")] // connector lines turned off
    [InlineData(22, 361, 300, "FFFFFF")] // the axis starts at zero, so small steps are thin
    [InlineData(25, 670, 281, "156082")] // a change of zero is a thin line
    [InlineData(27, 499, 311, "E97132")] // the first of two series
    [InlineData(27, 699, 365, "E97132")] // the second one has a running sum of its own
    public void ColumnsStandWhereOfficeDrawsThem(int number, int x, int y, string expected) {
        OfficeImageExportResult image = Render(number);

        Assert.DoesNotContain(image.Diagnostics, diagnostic => diagnostic.Code is OfficeDiagnosticCodes.ChartApproximation or OfficeDiagnosticCodes.UnsupportedChart);
        Assert.True(OfficePngReader.TryDecode(image.Bytes, out OfficeRasterImage? raster));
        OfficeColor actual = raster!.GetPixel(x, y), wanted = OfficeColor.Parse("#" + expected);
        Assert.True(Math.Abs(actual.R - wanted.R) <= 12 && Math.Abs(actual.G - wanted.G) <= 12 && Math.Abs(actual.B - wanted.B) <= 12,
            $"{actual.ToRgbHex()} instead of {expected}");
    }

    private static OfficeImageExportResult Render(int number) {
        using PowerPointDocument document = PowerPointDocument.Load(Fixture);
        return document.Slides[number - 1].ToImage();
    }
}
