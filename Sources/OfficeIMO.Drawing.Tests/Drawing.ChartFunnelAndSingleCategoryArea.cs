using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class DrawingChartFunnelAndSingleCategoryAreaTests {
    private const double Width = 320;
    private const double Height = 240;

    [Fact]
    public void FunnelDrawsOneCenteredStagePerValueWithAreaProportionalWidths() {
        OfficeDrawing drawing = Render(OfficeChartType.Funnel, new[] { "Leads", "Qualified", "Won" },
            new OfficeSeries("Pipeline", new[] { 100d, 50d, 25d }));

        var stages = Stages(drawing);
        Assert.Equal(3, stages.Length);
        double center = Mid(stages[0]).X;
        for (int i = 0; i < stages.Length; i++) {
            Assert.Equal(center, Mid(stages[i]).X, 6);
            foreach (OfficePoint point in stages[i]) {
                Assert.InRange(point.X, 0, Width);
                Assert.InRange(point.Y, 0, Height);
            }
            if (i > 0) Assert.True(stages[i].Min(point => point.Y) >= stages[i - 1].Max(point => point.Y));
        }
        Assert.Equal(.5, MidWidth(stages[1]) / MidWidth(stages[0]), 6);
        Assert.Equal(.25, MidWidth(stages[2]) / MidWidth(stages[0]), 6);
    }

    [Fact]
    public void FunnelLeavesAZeroStageEmptyAndRejectsSeveralSeries() {
        var categories = new[] { "Leads", "Qualified", "Won" };
        OfficeDrawing drawing = Render(OfficeChartType.Funnel, categories, new OfficeSeries("Pipeline", new[] { 100d, 0d, 25d }));

        Assert.Equal(2, Stages(drawing).Length);
        Assert.Throws<NotSupportedException>(() => Render(OfficeChartType.Funnel, categories,
            new OfficeSeries("A", new[] { 1d, 2d, 3d }), new OfficeSeries("B", new[] { 1d, 2d, 3d })));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void SingleCategoryAreaDrawsOnlyItsExplicitMarker(bool showMarkers) {
        var series = new OfficeSeries("Total", new[] { 5d }) {
            ShowMarkers = showMarkers,
            MarkerShape = OfficeChartMarkerShape.Circle
        };
        OfficeDrawing drawing = Render(OfficeChartType.Area, new[] { "Only" }, new OfficeChartLayout() { ShowLegend = false, ShowMarkers = true }, series);

        OfficeColor seriesColor = OfficeChartDrawingRenderer.GetSeriesColor(0);
        Assert.DoesNotContain(drawing.Shapes, shape => shape.Shape.Kind == OfficeShapeKind.Polygon && shape.Shape.FillColor == seriesColor);
        Assert.Equal(showMarkers ? 1 : 0, drawing.Shapes.Count(shape => shape.Shape.Kind == OfficeShapeKind.Ellipse));
    }

    private static OfficeDrawing Render(OfficeChartType kind, string[] categories, params OfficeSeries[] series) =>
        Render(kind, categories, new OfficeChartLayout() { ShowLegend = false }, series);

    private static OfficeDrawing Render(OfficeChartType kind, string[] categories, OfficeChartLayout layout, params OfficeSeries[] series) =>
        OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(kind, new OfficeChartData(categories, series)) {
            Width = global::OfficeIMO.OfficeLength.Points(Width),
            Height = global::OfficeIMO.OfficeLength.Points(Height),
            Layout = layout
        }, new OfficeChartRenderOptions { ExpandToMinimumCanvas = false });

    private static OfficePoint[][] Stages(OfficeDrawing drawing) => drawing.Shapes
        .Where(shape => shape.Shape.Kind == OfficeShapeKind.Polygon && shape.Shape.Points.Count == 4)
        .Select(shape => shape.Shape.Points.Select(point => new OfficePoint(shape.X + point.X, shape.Y + point.Y)).ToArray())
        .ToArray();

    private static OfficePoint Mid(OfficePoint[] stage) =>
        new((stage.Min(point => point.X) + stage.Max(point => point.X)) / 2, (stage.Min(point => point.Y) + stage.Max(point => point.Y)) / 2);

    // Equal-height trapezoids: the mean of the top and bottom edges is the stage's midpoint width.
    private static double MidWidth(OfficePoint[] stage) {
        var top = stage.OrderBy(point => point.Y).Take(2).ToArray();
        var bottom = stage.OrderByDescending(point => point.Y).Take(2).ToArray();
        return (Math.Abs(top[0].X - top[1].X) + Math.Abs(bottom[0].X - bottom[1].X)) / 2;
    }
}
