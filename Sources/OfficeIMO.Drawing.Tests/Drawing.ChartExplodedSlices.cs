using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class DrawingChartExplodedSlicesTests {
    [Theory]
    [InlineData(OfficeChartType.Pie)]
    [InlineData(OfficeChartType.Doughnut)]
    public void ExplodedSlice_OffsetsOnlySelectedPointAndFitsCanvas(OfficeChartType kind) {
        var series = new OfficeSeries("Status", new[] { 5d, 5d }) {
            PointExplosions = new[] { 25, 0 }
        };
        var data = new OfficeChartData(new[] { "A", "B" }, new[] { series });
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(kind, data) {
                Width = global::OfficeIMO.OfficeLength.Points(320),
                Height = global::OfficeIMO.OfficeLength.Points(240),
                Layout = new OfficeChartLayout() { ShowLegend = false }
            }, new OfficeChartRenderOptions { ExpandToMinimumCanvas = false });
        OfficeDrawingShape[] slices = ChartSliceGeometry.Slices(drawing);
        Assert.Equal(2, slices.Length);
        double firstX = slices[0].X + ChartSliceGeometry.Vertices(slices[0].Shape)[0].X;
        double secondX = slices[1].X + ChartSliceGeometry.Vertices(slices[1].Shape)[0].X;
        if (kind == OfficeChartType.Pie) {
            double centerY = slices[0].Y + ChartSliceGeometry.Vertices(slices[0].Shape)[0].Y;
            OfficePoint outer = ChartSliceGeometry.Vertices(slices[0].Shape)[1];
            double radius = Math.Sqrt(Math.Pow(slices[0].X + outer.X - firstX, 2) +
                Math.Pow(slices[0].Y + outer.Y - centerY, 2));
            Assert.Equal(radius * 0.25D, firstX - secondX, 7);
        } else {
            Assert.True(firstX > secondX);
        }
        foreach (OfficeDrawingShape slice in slices)
            foreach (OfficePoint point in ChartSliceGeometry.Vertices(slice.Shape)) {
                Assert.InRange(slice.X + point.X, -0.000001D, 320.000001D);
                Assert.InRange(slice.Y + point.Y, -0.000001D, 240.000001D);
            }
    }

    [Fact]
    public void InnerDoughnutRing_ExplosionUsesItsOwnRadius() {
        var data = new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("Inner", new[] { 5d, 5d }) {
                PointExplosions = new[] { 25, 0 }
            },
            new OfficeSeries("Outer", new[] { 5d, 5d })
        });
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Doughnut, data) {
                Width = global::OfficeIMO.OfficeLength.Points(320),
                Height = global::OfficeIMO.OfficeLength.Points(240),
                Layout = new OfficeChartLayout() { ShowLegend = false }
            }, new OfficeChartRenderOptions { ExpandToMinimumCanvas = false });
        OfficeDrawingShape[] slices = ChartSliceGeometry.Slices(drawing);
        Assert.Equal(4, slices.Length);
        double explodedFirstX = slices[0].X + ChartSliceGeometry.Vertices(slices[0].Shape)[0].X;
        double innerSecondX = slices[1].X + ChartSliceGeometry.Vertices(slices[1].Shape)[0].X;
        double outerFirstY = slices[2].Y + ChartSliceGeometry.Vertices(slices[2].Shape)[0].Y;
        double outerSecondY = slices[3].Y + ChartSliceGeometry.Vertices(slices[3].Shape)[0].Y;
        double centerY = (outerFirstY + outerSecondY) / 2D;
        double innerOuterRadius = slices[1].Y + ChartSliceGeometry.Vertices(slices[1].Shape)[0].Y - centerY;
        Assert.Equal(innerOuterRadius * 0.25D, explodedFirstX - innerSecondX, 7);
    }

    [Fact]
    public void ExplosionValues_AreAlignedBoundedAndRetainedAcrossSeriesCopies() {
        var series = new OfficeSeries("Status", new[] { 5d, 5d }) {
            PointExplosions = new[] { 25, 0 },
            PointStyles = new OfficeChartPointStyle?[] { null, null },
            ShowInLegend = false
        };
        Assert.Equal(new[] { 25, 0 }, series.PointExplosions);
        Assert.Throws<ArgumentException>(() => series with { PointExplosions = new[] { 25 } });
        Assert.Throws<ArgumentOutOfRangeException>(() => series with { PointExplosions = new[] { 401, 0 } });
        var data = new OfficeChartData(new[] { "A", "B" }, new[] { series });
        Assert.Throws<NotSupportedException>(() => OfficeChartDrawingRenderer.Render(
            new OfficeChartSnapshot(OfficeChartType.Line, data) {
                Width = global::OfficeIMO.OfficeLength.Points(320),
                Height = global::OfficeIMO.OfficeLength.Points(240)
            }));
    }
}
