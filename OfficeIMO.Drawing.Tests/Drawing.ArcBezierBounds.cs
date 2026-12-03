using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Drawing.Tests;

public sealed class DrawingArcBezierBoundsTests {
    [Theory]
    [InlineData(30D, 90D)]
    [InlineData(-120D, 200D)]
    [InlineData(200D, -150D)]
    public void ArcCubicsBreakAtAxisExtremesSoControlPointsStayInsideTheArcBounds(double startDegrees, double sweepDegrees) {
        const double radius = 100D;
        double start = startDegrees * Math.PI / 180D, sweep = sweepDegrees * Math.PI / 180D;
        var first = new OfficePoint(Math.Cos(start) * radius, Math.Sin(start) * radius);
        List<OfficePathCommand> commands = OfficeGeometry.CreateEllipticalArcCubicBezierCommands(first, radius, radius, start, sweep);

        // Bounds of the true arc: its end points plus every axis extreme it passes.
        var extremes = new List<OfficePoint> { first, commands[commands.Count - 1].Point };
        for (int quarter = -8; quarter <= 8; quarter++) {
            double angle = quarter * Math.PI / 2D;
            if ((angle - start) / sweep is > 0D and < 1D) extremes.Add(new OfficePoint(Math.Cos(angle) * radius, Math.Sin(angle) * radius));
        }
        double minX = extremes.Min(point => point.X) - 1E-9, maxX = extremes.Max(point => point.X) + 1E-9;
        double minY = extremes.Min(point => point.Y) - 1E-9, maxY = extremes.Max(point => point.Y) + 1E-9;

        Assert.All(commands, command => {
            Assert.Equal(OfficePathCommandKind.CubicBezierTo, command.Kind);
            foreach (OfficePoint point in new[] { command.ControlPoint1, command.ControlPoint2, command.Point }) {
                Assert.InRange(point.X, minX, maxX);
                Assert.InRange(point.Y, minY, maxY);
            }
        });
    }

    [Fact]
    public void CircularSectorPathsCloseWithCubicArcs() {
        List<OfficePathCommand> pie = OfficeGeometry.CreateCircularSectorPathCommands(50D, 50D, 40D, 0D, 0D, Math.PI);
        Assert.Equal(new OfficePoint(50D, 50D), pie[0].Point);
        Assert.Equal(OfficePathCommandKind.LineTo, pie[1].Kind);
        Assert.Equal(2, pie.Count(command => command.Kind == OfficePathCommandKind.CubicBezierTo));
        Assert.Equal(OfficePathCommandKind.Close, pie[pie.Count - 1].Kind);

        List<OfficePathCommand> ring = OfficeGeometry.CreateCircularSectorPathCommands(50D, 50D, 40D, 20D, 0D, Math.PI);
        Assert.Equal(4, ring.Count(command => command.Kind == OfficePathCommandKind.CubicBezierTo));
        OfficePoint innerEnd = ring[ring.Count - 2].Point;
        Assert.Equal(70D, innerEnd.X, 9);
        Assert.Equal(50D, innerEnd.Y, 9);
    }
}
