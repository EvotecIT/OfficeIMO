using OfficeIMO.Drawing;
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
