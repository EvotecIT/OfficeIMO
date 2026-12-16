using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public class ChartPhysicalSizeTests {
    [Fact]
    public void SnapshotRetainsExactPhysicalDimensionsThroughResizeAndRendering() {
        var marker = new OfficeSeries("Sales", new[] { 4D }) {
            ShowMarkers = true,
            MarkerSize = OfficeLength.Emus(1270001)
        };
        var data = new OfficeChartData(new[] { "A" }, new[] { marker });
        Assert.Equal(1270001L, (marker with { ShowInLegend = false }).MarkerSize!.Value.ToEmus());
        Assert.Null(new OfficeSeries("Default", new[] { 4D }).MarkerSize);
        Assert.Throws<ArgumentOutOfRangeException>(() => new OfficeSeries("Invalid", new[] { 4D }) {
            ShowMarkers = true,
            MarkerSize = OfficeLength.Zero
        });
        Assert.Throws<ArgumentOutOfRangeException>(() => new OfficeSeries("Invalid", new[] { 4D }) {
            ShowMarkers = true,
            MarkerSize = OfficeLength.Emus(-1)
        });
        var snapshot = new OfficeChartSnapshot(OfficeChartType.ColumnClustered, data) {
            Name = "Sales",
            Width = OfficeLength.Emus(1270001),
            Height = OfficeLength.Inches(2)
        };
        var resized = snapshot with { Width = OfficeLength.Centimeters(5), Height = snapshot.Height };

        Assert.Equal(1270001, snapshot.Width.ToEmus());
        Assert.Equal(OfficeLength.Inches(2), resized.Height);
        Assert.Same(snapshot.Data, resized.Data);
        Assert.Same(snapshot.Style, resized.Style);
        Assert.Same(snapshot.Layout, resized.Layout);
        var drawing = OfficeChartDrawingRenderer.Render(resized, new OfficeChartRenderOptions { ExpandToMinimumCanvas = false });
        Assert.Equal(resized.Width.ToPoints(), drawing.Width);
        Assert.Equal(resized.Height.ToPoints(), drawing.Height);
        Assert.Throws<ArgumentOutOfRangeException>(() => snapshot with { Width = OfficeLength.Zero, Height = snapshot.Height });
        Assert.Throws<ArgumentOutOfRangeException>(() => new OfficeChartSnapshot(OfficeChartType.ColumnClustered, data) {
            Name = "Invalid",
            Width = OfficeLength.Points(-1),
            Height = snapshot.Height
        });
        Assert.Equal(1270001, snapshot.Width.ToEmus());
    }
}
