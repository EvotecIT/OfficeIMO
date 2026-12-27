using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Compares the shadows and bevels of charts with the PowerPoint exports described in Documents/Charts/Effects/PROVENANCE.md.</summary>
public sealed class PowerPointChartEffectsTests {
    private static string FixtureFolder => Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Documents", "Charts", "Effects");

    // Pixels of the 960 x 540 slide with the colours of the PowerPoint export.
    [Theory]
    [InlineData("effects", 4, 278, 400, "808080")] // beside a column
    [InlineData("effects", 4, 310, 460, "FFFFFF")] // the shadow ends at the plot area
    [InlineData("effects", 14, 230, 400, "6178A2")] // seen through a half transparent fill, which weakens it
    [InlineData("effects", 25, 452, 400, "FFFFFF")] // a point with its own fill has no shadow
    [InlineData("theme-effects", 3, 292, 400, "00B050")] // the second effect of the theme for style 18
    [InlineData("theme-effects", 5, 292, 400, "E6E6E6")] // no effect for style 34
    [InlineData("bevels", 6, 232, 300, "898989")] // the flat part in the light
    [InlineData("bevels", 6, 232, 195, "C5C5C5")] // the edge towards the light
    [InlineData("bevels", 6, 205, 400, "5D5D5D")] // an edge away from it
    [InlineData("bevels", 16, 238, 300, "888888")] // bevels that meet in the middle
    public void ShadowsAndBevelsHaveTheColoursOfOffice(string file, int number, int x, int y, string expected) {
        OfficeImageExportResult image = Render(file, number, OfficeChartFidelity.Strict);

        Assert.DoesNotContain(image.Diagnostics, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ChartApproximation);
        Assert.True(OfficePngReader.TryDecode(image.Bytes, out OfficeRasterImage? raster));
        OfficeColor actual = raster!.GetPixel(x, y), wanted = OfficeColor.Parse("#" + expected);
        Assert.True(Math.Abs(actual.R - wanted.R) <= 12 && Math.Abs(actual.G - wanted.G) <= 12 && Math.Abs(actual.B - wanted.B) <= 12,
            $"{actual.ToRgbHex()} instead of {expected}");
    }

    [Theory]
    [InlineData("effects", 7)] // a resized shadow
    [InlineData("effects", 28)] // an inner shadow
    [InlineData("effects", 29)] // a glow
    [InlineData("bevels", 8)] // another light
    [InlineData("bevels", 10)] // another profile
    [InlineData("bevels", 19)] // a gradient
    public void OtherEffectsAreReported(string file, int number) =>
        Assert.Contains(Render(file, number, OfficeChartFidelity.BestEffort).Diagnostics,
            diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ChartApproximation);

    [Theory]
    [InlineData(20, 200, 760, false)] // twenty bubbles of about thirty facets
    [InlineData(6000, 6000, 6160, true)] // one shape for each bubble
    public void AChartWithManyPointsKeepsItsShapesButNotTheirEffects(int points, int least, int most, bool reported) {
        double[] values = Enumerable.Range(1, points).Select(value => (double)value).ToArray();
        var style = new OfficeChartPointStyle(OfficeColor.Red).WithEffects(
            new OfficeChartEffects(new OfficeShadow(OfficeColor.Black, 0.5D, 2D, 2D, 4D), new OfficeChartBevel(5D, 2D, 0D)));
        OfficeSeries series = OfficeSeries.CreateStoredBubble("Bubbles", values, values, values, OfficeColor.Red, null,
            markerOutlineColor: null, markerOutlineWidth: null, showMarkerOutline: false) with { SeriesStyle = style };
        var snapshot = new OfficeChartSnapshot(OfficeChartType.Bubble,
            new OfficeChartData(values.Select(value => value.ToString(System.Globalization.CultureInfo.InvariantCulture)).ToArray(), new[] { series }));
        var diagnostics = new List<OfficeDiagnostic>();

        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(snapshot, null, diagnostics);

        Assert.InRange(CountShapes(drawing), least, most);
        Assert.Equal(reported, diagnostics.Any(diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ChartApproximation &&
            diagnostic.Severity == OfficeDiagnosticSeverity.Information && diagnostic.LossKind == OfficeConversionLossKind.None));
    }

    private static int CountShapes(OfficeDrawing drawing) => drawing.Elements.Count + drawing.Elements.OfType<OfficeDrawingGroup>().Sum(group => CountShapes(group.Drawing));

    private static OfficeImageExportResult Render(string file, int number, OfficeChartFidelity fidelity) {
        using PowerPointDocument document = PowerPointDocument.Load(Path.Combine(FixtureFolder, file + ".pptx"));
        return document.Slides[number - 1].ToImage(new PowerPointImageExportOptions {
            Format = OfficeImageExportFormat.Png, ChartRendering = { Fidelity = fidelity }
        });
    }
}
