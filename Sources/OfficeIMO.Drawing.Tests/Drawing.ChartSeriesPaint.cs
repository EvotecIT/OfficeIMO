using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class DrawingChartSeriesPaintTests {
    [Theory]
    [InlineData(OfficeChartType.ColumnClustered)]
    [InlineData(OfficeChartType.Bubble)]
    public void PointPaintOverridesInheritFillAndOutlineIndependently(OfficeChartType kind) {
        var series = kind == OfficeChartType.Bubble
            ? OfficeSeries.CreateBubble("Paint", new[] { 1d, 2d, 3d }, new[] { 4d, 5d, 6d }, new[] { 1d, 2d, 3d })
            : new OfficeSeries("Paint", new[] { 4d, 5d, 6d });
        var paint = new OfficeChartPointStyle(noFill: true, outlineColor: OfficeColor.Red, outlineWidth: global::OfficeIMO.OfficeLength.Points(3), showOutline: true);
        series = series with { SeriesStyle = paint, PointStyles = new OfficeChartPointStyle?[] {
            new(outlineColor: OfficeColor.Blue), new(fillColor: OfficeColor.Green), new(showOutline: false)
        }, ShowInLegend = false };
        Assert.Same(paint, series.SeriesStyle);
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(kind, new OfficeChartData(new[] { "A", "B", "C" }, new[] { series })) {
            Name = "Paint",
            Width = global::OfficeIMO.OfficeLength.Points(640),
            Height = global::OfficeIMO.OfficeLength.Points(360),
            Layout = new OfficeChartLayout() { ShowLegend = false }
        });
        var points = drawing.Shapes.Where(shape => shape.Shape.Kind == (kind == OfficeChartType.Bubble
            ? OfficeShapeKind.Ellipse : OfficeShapeKind.Rectangle) && shape.Shape.StrokeWidth == 3).ToArray();
        Assert.Contains(points, point => point.Shape.FillColor == null && point.Shape.StrokeColor == OfficeColor.Blue);
        Assert.Contains(points, point => point.Shape.FillColor == OfficeColor.Green && point.Shape.StrokeColor == OfficeColor.Red);
        Assert.DoesNotContain(drawing.Shapes, point => point.Shape.FillColor == OfficeColor.Red);
    }
}
