using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class DrawingChartPieArcSmoothnessTests {
    [Fact]
    public void LargePieSliceEdgesStayWithinAFiftiethOfAPointOfTheCircle() {
        var data = new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("Values", new[] { 3d, 1d })
        });
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot("", null,
            OfficeChartType.Pie, data, global::OfficeIMO.OfficeLength.Points(600), global::OfficeIMO.OfficeLength.Points(600),
            layout: new OfficeChartLayout(showLegend: false)));

        OfficeDrawingShape[] slices = drawing.Shapes.Where(shape => shape.Shape.Kind == OfficeShapeKind.Polygon).ToArray();
        Assert.Equal(2, slices.Length);
        foreach (OfficeDrawingShape slice in slices) {
            IReadOnlyList<OfficePoint> points = slice.Shape.Points;
            OfficePoint center = points[0];
            double radius = Distance(center, points[1]);
            Assert.True(radius > 200D, "The pie should fill most of the 600 pt canvas.");
            double largestGap = 0D;
            for (int index = 2; index < points.Count; index++) {
                var middle = new OfficePoint((points[index - 1].X + points[index].X) / 2D, (points[index - 1].Y + points[index].Y) / 2D);
                largestGap = Math.Max(largestGap, radius - Distance(center, middle));
            }
            Assert.InRange(largestGap, 0D, 0.025D);
        }
    }

    private static double Distance(OfficePoint first, OfficePoint second) =>
        Math.Sqrt(Math.Pow(first.X - second.X, 2D) + Math.Pow(first.Y - second.Y, 2D));
}
