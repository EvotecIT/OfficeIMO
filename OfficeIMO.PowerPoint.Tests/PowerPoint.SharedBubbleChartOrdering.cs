using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using Xunit;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace OfficeIMO.Tests;

public class PowerPointSharedBubbleChartOrderingTests {
    [Fact]
    public void BubbleChart_SnapshotUsesNativeSeriesOrder() {
        using PowerPointDocument presentation =
            PowerPointDocument.Create(new MemoryStream());
        var data = new OfficeChartData(new[] { "1" }, new[] {
            OfficeSeries.CreateBubble(
                "First", new[] { 1D }, new[] { 10D }, new[] { 4D }),
            OfficeSeries.CreateBubble(
                "Second", new[] { 2D }, new[] { 20D }, new[] { 9D })
        });
        PowerPointChart chart = presentation.AddSlide().AddChart(
            OfficeChartType.Bubble, data);
        C.ChartSpace markup = PowerPointPackageFixture.ReadChartSpace(chart);
        C.BubbleChartSeries[] nativeSeries = markup
            .Descendants<C.BubbleChartSeries>().ToArray();
        nativeSeries[0].Order!.Val = 1U;
        nativeSeries[1].Order!.Val = 0U;
        PowerPointPackageFixture.WriteChartSpace(chart, markup);

        Assert.True(chart.TryGetOfficeSnapshot(
            out OfficeChartSnapshot snapshot));
        Assert.Equal(new[] { "Second", "First" },
            snapshot.Data.Series.Select(series => series.Name));
        Assert.Equal(new[] { 20D, 10D },
            snapshot.Data.Series.Select(series => series.Values[0]));

        nativeSeries[0].Order.Val = 0U;
        PowerPointPackageFixture.WriteChartSpace(chart, markup);
        Assert.False(chart.TryGetOfficeSnapshot(out _));
        nativeSeries[0].Order.Remove();
        PowerPointPackageFixture.WriteChartSpace(chart, markup);
        Assert.False(chart.TryGetOfficeSnapshot(out _));
    }
}
