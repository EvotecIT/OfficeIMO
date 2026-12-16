using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class DrawingChartPieArcSmoothnessTests {
    [Theory]
    [InlineData(OfficeChartType.Pie)]
    [InlineData(OfficeChartType.Doughnut)]
    public void SliceEdgesAreCubicArcsOnTheCircle(OfficeChartType kind) {
        var data = new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("Values", new[] { 3d, 1d })
        });
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(kind, data) {
            Width = global::OfficeIMO.OfficeLength.Points(600),
            Height = global::OfficeIMO.OfficeLength.Points(600),
            Layout = new OfficeChartLayout() { ShowLegend = false }
        });

        Assert.DoesNotContain(drawing.Shapes, shape => shape.Shape.Kind == OfficeShapeKind.Polygon);
        OfficeDrawingShape[] slices = ChartSliceGeometry.Slices(drawing);
        Assert.Equal(2, slices.Length);
        // The larger slice starts at the top and spans three quarters of the circle, so its bounds are the circle's.
        OfficeDrawingShape large = slices[0];
        double centerX = large.X + large.Shape.Width / 2D, centerY = large.Y + large.Shape.Height / 2D;
        Assert.Equal(large.Shape.Width, large.Shape.Height, 6);

        foreach (OfficeDrawingShape slice in slices) {
            IReadOnlyList<OfficePathCommand> commands = slice.Shape.PathCommands;
            // Straight edges are only the radial sides: one from the centre (pie) or between the rings (doughnut).
            Assert.Equal(1, commands.Count(command => command.Kind == OfficePathCommandKind.LineTo));
            OfficePoint current = default;
            foreach (OfficePathCommand command in commands) {
                if (command.Kind == OfficePathCommandKind.CubicBezierTo) {
                    OfficePoint start = Absolute(slice, current);
                    double arcRadius = Distance(centerX, centerY, start);
                    Assert.True(arcRadius > 50D, "The pie should fill most of the 600 pt canvas.");
                    for (int step = 1; step < 16; step++) {
                        OfficePoint point = Cubic(start, Absolute(slice, command.ControlPoint1),
                            Absolute(slice, command.ControlPoint2), Absolute(slice, command.Point), step / 16D);
                        // A quarter-circle cubic stays within 0.03% of the radius of the true circle.
                        Assert.InRange(Distance(centerX, centerY, point) - arcRadius, -0.0003D * arcRadius, 0.0003D * arcRadius);
                    }
                }
                if (command.Kind != OfficePathCommandKind.Close) current = command.Point;
            }
        }
    }

    private static OfficePoint Absolute(OfficeDrawingShape shape, OfficePoint point) => new(shape.X + point.X, shape.Y + point.Y);

    private static OfficePoint Cubic(OfficePoint p0, OfficePoint p1, OfficePoint p2, OfficePoint p3, double t) {
        double u = 1D - t;
        return new OfficePoint(
            u * u * u * p0.X + 3D * u * u * t * p1.X + 3D * u * t * t * p2.X + t * t * t * p3.X,
            u * u * u * p0.Y + 3D * u * u * t * p1.Y + 3D * u * t * t * p2.Y + t * t * t * p3.Y);
    }

    private static double Distance(double x, double y, OfficePoint point) =>
        Math.Sqrt(Math.Pow(point.X - x, 2D) + Math.Pow(point.Y - y, 2D));
}
