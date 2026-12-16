using OfficeIMO.Drawing;
using OfficeIMO.TestSupport.OpenXml;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class WordChartDataLabelsTests {
    private static WordChart AddSalesChart(WordDocument document) =>
        document.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "Q1", "Q2", "Q3" }, new[] {
            new OfficeSeries("Sales", new[] { 10d, 20d, 30d }),
            new OfficeSeries("Costs", new[] { 5d, 8d, 13d })
        }));

    [Fact]
    public void NewChartsHaveNoDataLabelsUntilATemplateTurnsThemOn() {
        using WordDocument document = WordDocument.Create();
        WordChart chart = AddSalesChart(document);
        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot before));
        Assert.False(before.Layout.ShowDataLabels);

        chart.DataLabels(new OfficeChartDataLabelTemplate { ShowValue = true, Position = OfficeChartDataLabelPosition.OutsideEnd, NumberFormat = "0.0" });

        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot after));
        Assert.True(after.Layout.ShowDataLabelValues);
        Assert.Equal(OfficeChartDataLabelPosition.OutsideEnd, after.Layout.DataLabelPosition);
        Assert.Equal("0.0", after.Layout.DataLabelNumberFormat);
        Assert.Empty(document.ValidateDocument());
    }

    [Fact]
    public void FormattingLabelsPreservesGroupFlagsAndSeriesOverrides() {
        using WordDocument document = WordDocument.Create();
        WordChart chart = AddSalesChart(document);
        chart.DataLabels(new OfficeChartDataLabelTemplate { ShowValue = true, ShowCategoryName = true });
        chart.SetSeriesDataLabels(0, 1, new OfficeChartDataLabelTemplate { Bold = true });
        chart.SetSeriesDataLabels(1, new OfficeChartDataLabelTemplate { ShowCategoryName = false, Bold = true });
        chart.SetSeriesDataLabels(1, 0, new OfficeChartDataLabelTemplate { Bold = true });

        var series = WordChartXml.Read(chart).Descendants<C.BarChartSeries>().ToArray();
        C.DataLabel firstPoint = Assert.Single(series[0].Descendants<C.DataLabel>());
        Assert.True(firstPoint.GetFirstChild<C.ShowValue>()!.Val!.Value);
        Assert.True(firstPoint.GetFirstChild<C.ShowCategoryName>()!.Val!.Value);
        C.DataLabels labels = series[1].GetFirstChild<C.DataLabels>()!;
        Assert.True(labels.GetFirstChild<C.ShowValue>()!.Val!.Value);
        C.DataLabel overridden = Assert.Single(labels.Elements<C.DataLabel>());
        Assert.True(overridden.GetFirstChild<C.ShowValue>()!.Val!.Value);
        Assert.False(overridden.GetFirstChild<C.ShowCategoryName>()!.Val!.Value);
        Assert.Empty(document.ValidateDocument());
    }

    [Fact]
    public void SeriesAndPointTemplatesLabelOnlyTheirTargetsAndSurviveSaving() {
        using var stream = new MemoryStream();
        using (WordDocument document = WordDocument.Create(stream)) {
            WordChart chart = AddSalesChart(document);
            chart.SetSeriesDataLabels("costs", new OfficeChartDataLabelTemplate { ShowValue = true });
            chart.SetSeriesDataLabels(0, 2, new OfficeChartDataLabelTemplate { ShowValue = true });
            Assert.Empty(document.ValidateDocument());
            document.Save();
        }

        stream.Position = 0;
        using WordDocument reloaded = WordDocument.Load(stream);
        Assert.True(Assert.Single(reloaded.Charts).TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.Equal(new[] { 1 }, snapshot.Layout.DataLabelSeriesIndexes);
        Assert.Equal(new[] { 2 }, snapshot.Layout.DataLabelPointIndexes![0]);
    }

    [Fact]
    public void PointTemplatesCannotSetLeaderLinesAndUnknownSeriesAreRejected() {
        using WordDocument document = WordDocument.Create();
        WordChart chart = AddSalesChart(document);
        Assert.Throws<ArgumentException>(() => chart.SetSeriesDataLabels(0, 1, new OfficeChartDataLabelTemplate { ShowLeaderLines = true }));
        Assert.Throws<InvalidOperationException>(() => chart.SetSeriesDataLabels("Profit", new OfficeChartDataLabelTemplate { ShowValue = true }));
        Assert.Throws<ArgumentException>(() => chart.SetSeriesDataLabels(0, new OfficeChartDataLabelTemplate { NumberFormat = " " }));
    }
}
