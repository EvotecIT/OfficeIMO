using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Draws the 3-D charts described in Documents/Charts/ThreeD/PROVENANCE.md.</summary>
public sealed class PowerPointChartThreeDTests {
    // The charts stand at 72, 63 points on their slides.
    private const double FrameLeft = 72D, FrameTop = 63D;

    // Where the coloured parts of the charts begin and end in PowerPoint's own export: columns at right angles, in perspective, in a view
    // without angles, turned to the left and behind each other, areas, pies from 30 and 15 degrees, and a pie that is pulled apart.
    [Theory]
    [InlineData(1, 141.1, 113.4, 587.8, 353.7)]
    [InlineData(2, 180D, 115.6, 547.4, 346.7)]
    [InlineData(5, 126D, 105.5, 604.3, 359.9)]
    [InlineData(8, 142.8, 113.4, 589.4, 353.7)]
    [InlineData(26, 157.2, 143.7, 552D, 341D)]
    [InlineData(51, 184.1, 129.8, 550.1, 351.5)]
    [InlineData(56, 133.9, 106.7, 586.3, 371.7)]
    [InlineData(60, 214.8, 107.2, 505.7, 372.2)]
    [InlineData(65, 126D, 107.2, 588.2, 371.2)]
    public void SolidsStandWherePowerPointDrawsThem(int slide, double left, double top, double right, double bottom) {
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(Read(slide));
        OfficeDrawingShape[] solids = drawing.Shapes.Where(item => IsColoured(GetFill(item))).ToArray();

        double[] expected = { left, top, right, bottom };
        double[] actual = {
            FrameLeft + solids.Min(item => item.X), FrameTop + solids.Min(item => item.Y),
            FrameLeft + solids.Max(item => item.X + item.Shape.Width), FrameTop + solids.Max(item => item.Y + item.Shape.Height)
        };
        Assert.All(expected.Zip(actual, (one, other) => (one, other)), pair => Assert.InRange(pair.other, pair.one - 7D, pair.one + 7D));
    }

    [Fact]
    public void SidesOfAColumnAreDarkerThanItsFront() {
        OfficeColor[] fills = OfficeChartDrawingRenderer.Render(Read(1)).Shapes.Select(GetFill).OfType<OfficeColor>().Where(color => IsColoured(color)).Distinct().ToArray();

        // Two series with a front, a side and a top each.
        Assert.Equal(6, fills.Length);
        Assert.Contains(OfficeColor.Parse("#156082"), fills);
        Assert.Contains(OfficeColor.Parse("#E97132"), fills);
        Assert.Equal(2, fills.Count(color => color.B > color.R && color.B < 0x82));
        Assert.Equal(2, fills.Count(color => color.R > color.B && color.R < 0xE9));
    }

    // The colours of a surface stand for steps of its value axis, so its legend lists those instead of the series.
    [Fact]
    public void LegendOfASurfaceListsItsBands() {
        string[] texts = OfficeChartDrawingRenderer.Render(Read(67)).Elements.OfType<OfficeDrawingText>().Select(text => text.Text).ToArray();

        Assert.All(Enumerable.Range(0, 9), band => Assert.Contains(band + "-" + (band + 1), texts));
        Assert.Contains("Series 4", texts);
    }

    // No view is flattened, and what stays approximate says so. A chart that is too small for its parts is still drawn.
    [Fact]
    public void EveryViewIsDrawnWithDepthAtAnySize() {
        using PowerPointDocument document = PowerPointDocument.Load(Fixture);
        var reported = new List<string>();
        foreach (PowerPointSlide slide in document.Slides) {
            PowerPointChart chart = slide.Charts.Single();
            OfficeImageExportResult image = chart.ToImage(new OfficeChartImageExportOptions { Format = OfficeImageExportFormat.Svg });
            reported.AddRange(image.Diagnostics.Select(item => item.Code + ": " + item.Message));

            Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot? snapshot));
            foreach ((double width, double height) in new[] { (1D, 1D), (12D, 90D), (90D, 12D), (60D, 45D) })
                OfficeChartDrawingRenderer.Render(snapshot! with { Width = OfficeLength.Points(width), Height = OfficeLength.Points(height) });
        }
        Assert.Equal(new[] { OfficeDiagnosticCodes.ChartApproximation + ": Thick chart walls and floors are drawn thin." }, reported);
    }

    private static string Fixture => Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Documents", "Charts", "ThreeD", "three-d.pptx");

    private static OfficeChartSnapshot Read(int slide) {
        using PowerPointDocument document = PowerPointDocument.Load(Fixture);
        Assert.True(document.Slides[slide - 1].Charts.Single().TryGetOfficeSnapshot(out OfficeChartSnapshot? snapshot));
        return snapshot!;
    }

    private static OfficeColor? GetFill(OfficeDrawingShape item) => item.Shape.FillGradient?.Stops[0].Color ?? item.Shape.FillColor;

    private static bool IsColoured(OfficeColor? color) => color is { } value && Math.Max(value.R, Math.Max(value.G, value.B)) - Math.Min(value.R, Math.Min(value.G, value.B)) > 20;
}
