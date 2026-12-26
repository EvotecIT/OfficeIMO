using OfficeIMO.Drawing;
using OfficeIMO.Word;
using Xunit;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using OfficeIMO.TestSupport.OpenXml;

namespace OfficeIMO.Tests;

public sealed class WordChartCacheBoundsTests {
    [Theory]
    [InlineData(OfficeChartType.Line)]
    [InlineData(OfficeChartType.Scatter)]
    public void CountedPointsAreDrawnInStrictMode(OfficeChartType type) {
        using var document = WordDocument.Create();
        var chart = document.AddChart(type, new OfficeChartData(new[] { "10", "20", "30" }, new[] { new OfficeSeries("Plan", new[] { 1d, 2d, 3d }) }));
        WordChartXml.Edit(document, chart, space => {
            foreach (var source in space.Descendants().Where(item => item is C.CategoryAxisData or C.XValues).ToArray()) source.Remove();
        });

        var image = chart.ToImage(new OfficeChartImageExportOptions {
            Format = OfficeImageExportFormat.Svg, ChartRendering = new OfficeChartRenderOptions { Fidelity = OfficeChartFidelity.Strict }
        });

        Assert.DoesNotContain(">20<", System.Text.Encoding.UTF8.GetString(image.Bytes));
        Assert.DoesNotContain(image.Diagnostics, item => item.Code == OfficeDiagnosticCodes.ChartApproximation);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Snapshot_DiscoversLaterCategoriesAndRetainsLongerSeries(bool laterHasLabels) {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.Line,new OfficeChartData(new[] { "A", "B", "C" }, new[] {
            new OfficeSeries("Short", new[] { 1d, 2d, 3d }), new OfficeSeries("Long", new[] { 4d, 5d, 6d }) }));
        WordChartXml.Edit(document, chart, space => {
            var series = space.Descendants<C.LineChartSeries>().ToArray();
            series[0].GetFirstChild<C.CategoryAxisData>()!.Remove();
            var cache = series[0].GetFirstChild<C.Values>()!.Descendants<C.NumberingCache>().Single();
            cache.PointCount!.Val = 1;
            foreach (var point in cache.Elements<C.NumericPoint>().Skip(1).ToArray()) point.Remove();
            if (!laterHasLabels) series[1].GetFirstChild<C.CategoryAxisData>()!.Remove();
        });
        Assert.True(chart.TryGetSnapshot(out var snapshot));
        Assert.Equal(laterHasLabels ? new[] { "A", "B", "C" } : new[] { "1", "2", "3" }, snapshot.Data.Categories);
        Assert.Equal(new[] { 1d, 0d, 0d }, snapshot.Data.Series[0].Values);
        Assert.Equal(new[] { 4d, 5d, 6d }, snapshot.Data.Series[1].Values);
    }

    [Theory]
    [InlineData(false, 10001u)]
    [InlineData(false, uint.MaxValue)]
    [InlineData(true, 10000u)]
    [InlineData(true, uint.MaxValue)]
    public void Snapshot_RejectsOversizedCacheInsteadOfTruncatingOrReindexing(bool changeIndex, uint value) {
        using WordDocument document = WordDocument.Create();
        WordChart chart = document.AddChart(OfficeChartType.Line,new OfficeChartData(new[] { "A", "B" },
            new[] { new OfficeSeries("Status", new[] { 1d, 2d }) }));
        WordChartXml.Edit(document, chart, space => {
            C.NumberingCache cache = space.Descendants<C.NumberingCache>().Single();
            if (changeIndex) cache.Elements<C.NumericPoint>().Last().Index = value;
            else cache.PointCount!.Val = value;
        });
        Assert.False(chart.TryGetSnapshot(out _));
    }

    [Fact]
    public void Snapshot_PreservesSparseCachePositionsWithinTheSupportedBound() {
        using WordDocument document = WordDocument.Create();
        WordChart chart = document.AddChart(OfficeChartType.Line,new OfficeChartData(new[] { "A", "B", "C" },
            new[] { new OfficeSeries("Status", new[] { 1d, 2d, 3d }) }));
        WordChartXml.Edit(document, chart, space =>
            space.Descendants<C.NumberingCache>().Single().Elements<C.NumericPoint>().ElementAt(1).Remove());
        Assert.True(chart.TryGetSnapshot(out WordChartInfo snapshot));
        Assert.Equal(new[] { 1d, 0d, 3d }, snapshot.Data.Series.Single().Values);
    }
}
