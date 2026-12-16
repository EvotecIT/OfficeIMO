using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using Xunit;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace OfficeIMO.Tests;

public sealed class PowerPointChartAxisTickBudgetTests {
    [Fact]
    public void Snapshot_RejectsRadarUnits() {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        var data = new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("Values", new[] { 3d, 4d }) });
        PowerPointChart radar = presentation.AddSlide().AddChart(OfficeChartType.Radar, data);
        C.ChartSpace markup = PowerPointPackageFixture.ReadChartSpace(radar);
        C.ValueAxis radarAxis = markup.Descendants<C.ValueAxis>().Single();
        radarAxis.AddChild(new C.MajorUnit { Val = 1 }, true);
        PowerPointPackageFixture.WriteChartSpace(radar, markup);
        Assert.False(radar.TryGetOfficeSnapshot(out _));
    }

    [Theory]
    [InlineData(OfficeChartType.ColumnClustered, false)]
    [InlineData(OfficeChartType.Scatter, true)]
    public void Snapshot_RejectsMajorUnitsThatCannotKeepNativeTicks(OfficeChartType kind,
        bool horizontal) {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        var data = new OfficeChartData(new[] { "0", "100" }, new[] {
            new OfficeSeries("Values", new[] { 0d, 100d }) {
                XValues = horizontal ? new[] { 0d, 100d } : null
            }
        });
        PowerPointChart chart = presentation.AddSlide().AddChart(kind, data);
        C.ChartSpace markup = PowerPointPackageFixture.ReadChartSpace(chart);
        C.ValueAxis axis = markup.Descendants<C.ValueAxis>().Single(item =>
                horizontal ? item.AxisPosition?.Val?.Value == C.AxisPositionValues.Bottom :
                    item.AxisPosition?.Val?.Value == C.AxisPositionValues.Left);
        axis.Scaling!.AddChild(new C.MinAxisValue { Val = 0 }, true);
        axis.Scaling.AddChild(new C.MaxAxisValue { Val = 100 }, true);
        axis.AddChild(new C.MajorUnit { Val = 2 }, true);
        PowerPointPackageFixture.WriteChartSpace(chart, markup);
        Assert.False(chart.TryGetOfficeSnapshot(out _));
        axis.GetFirstChild<C.MajorUnit>()!.Val = 25;
        PowerPointPackageFixture.WriteChartSpace(chart, markup);
        Assert.True(chart.TryGetOfficeSnapshot(out _));
        if (!horizontal) {
            axis.GetFirstChild<C.MajorUnit>()!.Val = 4;
            axis.AddChild(new C.MinorTickMark { Val = C.TickMarkValues.Outside }, true);
            Assert.Equal(C.TickMarkValues.Outside, axis.GetFirstChild<C.MinorTickMark>()?.Val?.Value);
            PowerPointPackageFixture.WriteChartSpace(chart, markup);
            Assert.True(chart.TryGetSnapshot(out PowerPointChartSnapshot native));
            Assert.Equal(OfficeChartAxisTickMark.Outside, native.Layout.VerticalAxisMinorTickMark);
            Assert.False(chart.TryGetOfficeSnapshot(out _));
        }
    }

    [Fact]
    public void Snapshot_TreatsEmptyNativeAxisDeleteAsHidden() {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        PowerPointChart chart = presentation.AddSlide().AddChart(OfficeChartType.ColumnClustered,
            new OfficeChartData(new[] { "A", "B" }, new[] {
                new OfficeSeries("Values", new[] { 1d, 2d })
            }));
        C.ChartSpace markup = PowerPointPackageFixture.ReadChartSpace(chart);
        C.ValueAxis axis = markup.Descendants<C.ValueAxis>().Single();
        axis.AddChild(new C.Delete(), true);

        PowerPointPackageFixture.WriteChartSpace(chart, markup);
        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.False(snapshot.Layout.ShowValueAxis);
    }
}
