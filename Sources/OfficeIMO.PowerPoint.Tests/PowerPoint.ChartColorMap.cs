using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Compares charts on a dark slide master with the PowerPoint export described in Documents/Charts/DarkMaster/PROVENANCE.md.</summary>
public sealed class PowerPointChartColorMapTests {
    // Pixels of the 960 x 540 slide with the colours of the PowerPoint export.
    [Theory]
    [InlineData(1, "224,320,FFE699 403,400,203864 581,320,00B050 760,320,C00000")] // the fills of points
    [InlineData(2, "402,400,FFE699 581,320,C00000 760,320,00B050")] // the chart's own map wins over the one of the slide
    [InlineData(3, "224,320,FFE699 725,289,00B050")] // the fill and outline of a series
    [InlineData(4, "217,190,FFE699 762,459,00B050")] // a gradient
    [InlineData(5, "221,330,00B050")] // the box of a label
    [InlineData(6, "233,194,00B050 609,229,FFE699")] // a marker and a line
    [InlineData(7, "560,320,FFE699 400,400,00B050 440,230,C00000")] // slices
    public void TextAndBackgroundColoursFollowTheMapOfTheSlide(int number, string points) {
        using PowerPointDocument presentation = PowerPointDocument.Load(Path.Combine(RepositoryTestPaths.Find(),
            "Sources", "OfficeIMO.TestAssets", "Documents", "Charts", "DarkMaster", "dark-master.pptx"));
        Assert.True(OfficePngReader.TryDecode(presentation.Slides[number - 1].ToImage().Bytes, out OfficeRasterImage? raster));

        Assert.True(CountPixels(raster!, 58, 30, 140, 60, "#FFE699") > 40, "The text of the slide takes its text colour.");
        Assert.True(CountPixels(raster!, 380, 90, 580, 125, "#000000") > 40, "PowerPoint draws a title without a colour black.");
        foreach (string[] point in points.Split(' ').Select(point => point.Split(','))) {
            OfficeColor actual = raster!.GetPixel(int.Parse(point[0]), int.Parse(point[1])), wanted = OfficeColor.Parse("#" + point[2]);
            Assert.True(Math.Abs(actual.R - wanted.R) <= 12 && Math.Abs(actual.G - wanted.G) <= 12 && Math.Abs(actual.B - wanted.B) <= 12,
                $"{actual.ToRgbHex()} instead of {point[2]} at {point[0]}, {point[1]}");
        }
    }

    private static int CountPixels(OfficeRasterImage raster, int left, int top, int right, int bottom, string color) {
        OfficeColor wanted = OfficeColor.Parse(color);
        int count = 0;
        for (int y = top; y < bottom; y++) for (int x = left; x < right; x++) if (raster.GetPixel(x, y) == wanted) count++;
        return count;
    }
}
